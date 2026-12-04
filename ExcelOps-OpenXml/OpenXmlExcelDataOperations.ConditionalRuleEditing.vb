Imports System.Globalization
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Color = System.Drawing.Color

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Lists the classic rules on a worksheet in priority order.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Detached rules. Extended worksheet rules remain in the file.</returns>
        Public Function GetConditionalFormattingRules(sheetName As String) As IReadOnlyList(Of ExcelConditionalRule)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName).Worksheet
                Return Array.AsReadOnly(worksheet.Elements(Of ConditionalFormatting)().SelectMany(
                    Function(group) group.Elements(Of ConditionalFormattingRule)().Select(
                        Function(rule) ReadConditionalRule(group, rule))).OrderBy(Function(rule) rule.Priority).ToArray())
            End Using
        End Function

        ''' <summary>Creates or replaces a classic conditional-formatting rule.</summary>
        ''' <param name="range">Target worksheet and rectangular range.</param>
        ''' <param name="rule">The rule. Use priority zero to append, or a positive priority to create or replace that priority.</param>
        ''' <returns>The assigned priority.</returns>
        Public Function SetConditionalFormattingRule(range As ExcelRange, rule As ExcelConditionalRule) As Integer
            ValidateFormattingRange(range)
            Return SetConditionalRule(range.SheetName, WorksheetRuleAddress(range), rule)
        End Function

        ''' <summary>Creates or replaces a classic conditional-formatting rule across multiple areas.</summary>
        ''' <param name="areas">Ordered, nonoverlapping areas on a single worksheet. Relative formulas use the first area's upper-left cell.</param>
        ''' <param name="rule">The rule with priority zero to append or a positive priority to create or replace.</param>
        ''' <returns>The assigned priority.</returns>
        Public Function SetConditionalFormattingRuleForAreas(areas As IReadOnlyList(Of ExcelRange), rule As ExcelConditionalRule) As Integer
            Dim ranges = ValidateWorksheetRuleAreas(areas)
            Return SetConditionalRule(ranges(0).SheetName, String.Join(" ", ranges.Select(AddressOf WorksheetRuleAddress)), rule)
        End Function

        Private Function SetConditionalRule(sheetName As String, address As String, rule As ExcelConditionalRule) As Integer
            If rule Is Nothing Then Throw New ArgumentNullException(NameOf(rule))
            If rule.Priority < 0 Then Throw New ArgumentOutOfRangeException(NameOf(rule))
            Dim expression = String.Equals(rule.Type, "expression", StringComparison.OrdinalIgnoreCase)
            Dim cellComparison = String.Equals(rule.Type, "cellIs", StringComparison.OrdinalIgnoreCase)
            Dim visual = If(expression OrElse cellComparison, Nothing, CreateConditionalVisual(rule))
            If Not [Enum].IsDefined(GetType(ExcelRuleOperator), rule.Comparison) Then Throw New ArgumentOutOfRangeException(NameOf(rule))
            Dim between = cellComparison AndAlso (rule.Comparison = ExcelRuleOperator.Between OrElse rule.Comparison = ExcelRuleOperator.NotBetween)
            Dim first = OptionalStoredRuleFormula(rule.Formula1)
            Dim second = OptionalStoredRuleFormula(rule.Formula2)
            If visual Is Nothing AndAlso (first Is Nothing OrElse (between AndAlso second Is Nothing)) Then
                Throw New ArgumentException("Expected rule formula operands.", NameOf(rule))
            End If
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim worksheet = part.Worksheet
                Dim existing = worksheet.Descendants(Of ConditionalFormattingRule)().ToArray()
                Dim previous = If(rule.Priority = 0, Nothing, existing.SingleOrDefault(Function(item) If(item.Priority?.Value, 0) = rule.Priority))
                If previous IsNot Nothing AndAlso previous.GetFirstChild(Of ConditionalFormattingRuleExtensionList)() IsNot Nothing Then
                    Throw UnsupportedOperation("Replacing conditional formatting with extensions")
                End If
                Dim priority = If(rule.Priority = 0, NextConditionalPriority(worksheet, existing), rule.Priority)
                If worksheet.Descendants(Of DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormattingRule)().
                    Any(Function(item) If(item.Priority?.Value, 0) = priority) Then
                    Throw UnsupportedOperation("Replacing an extended conditional formatting rule")
                End If
                Dim replacement As New ConditionalFormattingRule With {
                    .Type = If(visual Is Nothing, If(expression, ConditionalFormatValues.Expression, ConditionalFormatValues.CellIs),
                               New ConditionalFormatValues(visual?.LocalName)),
                    .Priority = priority, .StopIfTrue = rule.StopIfTrue
                }
                If visual IsNot Nothing Then
                    replacement.AppendChild(visual)
                Else
                    replacement.AppendChild(New Formula(first))
                    If cellComparison Then replacement.Operator = New ConditionalFormattingOperatorValues(ExcelStyleToken(rule.Comparison.ToString()))
                    If between Then replacement.AppendChild(New Formula(second))
                End If
                If rule.Formatting IsNot Nothing Then
                    Dim differential = CreateRuleStyle(rule.Formatting)
                    Dim styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                    InitializeCellFormats(styles)
                    If styles.DifferentialFormats Is Nothing Then styles.DifferentialFormats = New DifferentialFormats()
                    replacement.FormatId = WorksheetStyleTransfer.AppendStyleRecord(styles.DifferentialFormats, differential)
                    _editedStyles = styles
                End If
                Dim group = worksheet.Elements(Of ConditionalFormatting)().FirstOrDefault(
                    Function(item) String.Equals(item.SequenceOfReferences?.InnerText, address, StringComparison.OrdinalIgnoreCase))
                If group Is Nothing Then
                    group = New ConditionalFormatting With {.SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = address}}
                    Dim last = worksheet.Elements(Of ConditionalFormatting)().LastOrDefault()
                    If last Is Nothing Then
                        worksheet.AddChild(group)
                    Else
                        worksheet.InsertAfter(group, last)
                    End If
                End If
                group.AppendChild(replacement)
                If previous IsNot Nothing Then RemoveClassicConditionalRule(previous)
                _changedSheets.Add(part)
                Return priority
            End Using
        End Function

        ''' <summary>Removes the classic conditional-formatting rule with the specified priority.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="priority">The stored rule priority.</param>
        ''' <returns>True when a classic rule was removed.</returns>
        Public Function RemoveConditionalFormattingRule(sheetName As String, priority As Integer) As Boolean
            If priority < 1 Then Throw New ArgumentOutOfRangeException(NameOf(priority))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim rule = part.Worksheet.Descendants(Of ConditionalFormattingRule)().SingleOrDefault(Function(item) If(item.Priority?.Value, 0) = priority)
                If rule Is Nothing Then Return False
                If rule.GetFirstChild(Of ConditionalFormattingRuleExtensionList)() IsNot Nothing Then Throw UnsupportedOperation("Removing conditional formatting with extensions")
                RemoveClassicConditionalRule(rule)
                _changedSheets.Add(part)
                Return True
            End Using
        End Function

        Private Shared Sub RemoveClassicConditionalRule(rule As ConditionalFormattingRule)
            Dim parent = rule.Parent
            rule.Remove()
            If Not parent.HasChildren Then parent.Remove()
        End Sub

        Private Shared Function NextConditionalPriority(worksheet As Worksheet, existing As IEnumerable(Of ConditionalFormattingRule)) As Integer
            Dim classic = existing.Select(Function(item) If(item.Priority?.Value, 0)).DefaultIfEmpty().Max()
            Dim extended = worksheet.Descendants(Of DocumentFormat.OpenXml.Office2010.Excel.ConditionalFormattingRule)().
                Select(Function(item) If(item.Priority?.Value, 0)).DefaultIfEmpty().Max()
            Return System.Math.Max(classic, extended) + 1
        End Function

        Private Function ReadConditionalRule(group As ConditionalFormatting, rule As ConditionalFormattingRule) As ExcelConditionalRule
            Dim values = rule.Elements(Of Formula)().ToArray()
            Dim description As New ExcelConditionalRule With {
                .Type = rule.Type?.InnerText,
                .AppliesTo = group.SequenceOfReferences?.InnerText,
                .Priority = If(rule.Priority?.Value, 0),
                .Comparison = If(ParseStyleEnum(Of ExcelRuleOperator)(rule.Operator?.InnerText), ExcelRuleOperator.Equal),
                .Formula1 = values.ElementAtOrDefault(0)?.Text,
                .Formula2 = values.ElementAtOrDefault(1)?.Text,
                .StopIfTrue = If(rule.StopIfTrue?.Value, False),
                .Visual = ReadConditionalVisual(rule)
            }
            Dim style = ConditionalRuleStyle(rule)
            If style IsNot Nothing Then
                description.Formatting = New ExcelCellFormatting()
                OverlayRuleStyle(description.Formatting, style)
            End If
            Return description
        End Function

        Private Function ConditionalRuleStyle(rule As ConditionalFormattingRule) As DifferentialFormat
            If rule.FormatId Is Nothing Then Return Nothing
            Return CurrentStyles?.DifferentialFormats?.Elements(Of DifferentialFormat)().ElementAtOrDefault(CInt(rule.FormatId.Value))
        End Function

        Private Shared Function CreateRuleStyle(formatting As ExcelCellFormatting) As DifferentialFormat
            ValidateCellFormatting(formatting)
            Dim styles As New Stylesheet()
            InitializeCellFormats(styles)
            Dim format As New CellFormat()
            ApplyFormatChanges(styles, format, formatting, changesFont:=True, changesAlignment:=False,
                               changesBorders:=FormattingBorders(formatting).Any(Function(item) item IsNot Nothing),
                               edges:=RangeEdges.Left Or RangeEdges.Top Or RangeEdges.Right Or RangeEdges.Bottom)
            Dim result As New DifferentialFormat()
            Dim font = styles.Fonts.Elements(Of Font)().ElementAt(CInt(format.FontId.Value))
            If font.HasChildren Then result.Font = DirectCast(font.CloneNode(True), Font)
            If format.NumberFormatId IsNot Nothing Then
                result.NumberingFormat = New NumberingFormat With {.NumberFormatId = format.NumberFormatId.Value, .FormatCode = formatting.NumberFormat}
            End If
            If format.FillId IsNot Nothing Then
                Dim fill = styles.Fills.Elements(Of Fill)().ElementAt(CInt(format.FillId.Value)).PatternFill
                Dim color = ReadStyleColor(fill?.ForegroundColor)
                result.Fill = If(color Is Nothing, New Fill(New PatternFill With {.PatternType = PatternValues.None}),
                    New Fill(New PatternFill(WriteStyleColor(New BackgroundColor(), color))))
            End If
            If format.BorderId IsNot Nothing Then result.Border = DirectCast(styles.Borders.Elements(Of Border)().ElementAt(CInt(format.BorderId.Value)).CloneNode(True), Border)
            Return result
        End Function

        Private Shared Sub OverlayRuleStyle(formatting As ExcelCellFormatting, style As DifferentialFormat)
            Dim font = style.Font
            If font?.FontName IsNot Nothing Then formatting.FontName = font.FontName.Val?.Value
            If font?.FontSize IsNot Nothing Then formatting.FontSize = font.FontSize.Val?.Value
            If font?.Bold IsNot Nothing Then formatting.Bold = If(font.Bold.Val?.Value, True)
            If font?.Italic IsNot Nothing Then formatting.Italic = If(font.Italic.Val?.Value, True)
            If font?.Strike IsNot Nothing Then formatting.Strikethrough = If(font.Strike.Val?.Value, True)
            If font?.Underline IsNot Nothing Then formatting.Underline = If(ParseStyleEnum(Of ExcelFontUnderline)(font.Underline.Val?.InnerText), ExcelFontUnderline.Single)
            If font?.Color IsNot Nothing Then
                formatting.FontColor = Nothing
                formatting.FontStyleColor = ReadStyleColor(font.Color)
            End If
            Dim fill = style.Fill?.PatternFill
            Dim color = If(DirectCast(fill?.BackgroundColor, ColorType), fill?.ForegroundColor)
            If color IsNot Nothing Then
                formatting.FillColor = Nothing
                formatting.FillStyleColor = ReadStyleColor(color)
            ElseIf fill?.PatternType?.Value = PatternValues.None Then
                formatting.FillStyleColor = Nothing
                formatting.FillColor = System.Drawing.Color.Empty
            End If
            If style.Border?.LeftBorder IsNot Nothing Then formatting.LeftBorder = ReadStyleBorder(style.Border.LeftBorder)
            If style.Border?.RightBorder IsNot Nothing Then formatting.RightBorder = ReadStyleBorder(style.Border.RightBorder)
            If style.Border?.TopBorder IsNot Nothing Then formatting.TopBorder = ReadStyleBorder(style.Border.TopBorder)
            If style.Border?.BottomBorder IsNot Nothing Then formatting.BottomBorder = ReadStyleBorder(style.Border.BottomBorder)
            If style.NumberingFormat?.FormatCode IsNot Nothing Then formatting.NumberFormat = style.NumberingFormat.FormatCode.Value
        End Sub

    End Class

End Namespace
