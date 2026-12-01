Imports System.Globalization
Imports System.IO
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared Sub AppendExcel2003CellRules(worksheet As Worksheet, source As XElement, styles As DifferentialFormats)
            Dim priority As Integer
            For Each legacy In source.Elements(Excel2003Options + "ConditionalFormatting")
                Dim appliesTo = Excel2003RuleAddresses(legacy)
                Dim formatting As New ConditionalFormatting With {.SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = appliesTo}}
                For Each condition In legacy.Elements(Excel2003Options + "Condition")
                    priority += 1
                    Dim qualifier = Excel2003Option(condition, "Qualifier")
                    Dim formula1 = Excel2003RuleFormula(Excel2003Option(condition, "Value1"), appliesTo)
                    Dim formula2 = Excel2003RuleFormula(Excel2003Option(condition, "Value2"), appliesTo)
                    Dim rule As New ConditionalFormattingRule With {
                        .Type = If(qualifier Is Nothing, ConditionalFormatValues.Expression, ConditionalFormatValues.CellIs),
                        .Priority = priority, .StopIfTrue = True
                    }
                    If qualifier IsNot Nothing Then rule.Operator = New EnumValue(Of ConditionalFormattingOperatorValues) With {.InnerText = Excel2003RuleOperator(qualifier)}
                    If formula1 Is Nothing Then Throw New InvalidDataException("An Excel XML Spreadsheet conditional rule has no formula.")
                    rule.AppendChild(New Formula(formula1))
                    If formula2 IsNot Nothing Then rule.AppendChild(New Formula(formula2))
                    Dim format = ReadExcel2003DifferentialStyle(condition.Element(Excel2003Options + "Format"))
                    If format.HasChildren Then
                        rule.FormatId = CUInt(styles.ChildElements.Count)
                        styles.AppendChild(format)
                    End If
                    formatting.AppendChild(rule)
                Next
                If formatting.HasChildren Then worksheet.AppendChild(formatting)
            Next

            Dim validations As New DataValidations()
            For Each legacy In source.Elements(Excel2003Options + "DataValidation")
                Dim appliesTo = Excel2003RuleAddresses(legacy)
                Dim kind = Excel2003Option(legacy, "Type")
                Dim validation As New DataValidation With {
                    .SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = appliesTo},
                    .AllowBlank = legacy.Element(Excel2003Options + "UseBlank") IsNot Nothing,
                    .ShowDropDown = legacy.Element(Excel2003Options + "ComboHide") IsNot Nothing,
                    .ShowInputMessage = legacy.Element(Excel2003Options + "InputHide") Is Nothing,
                    .ShowErrorMessage = legacy.Element(Excel2003Options + "ErrorHide") Is Nothing,
                    .PromptTitle = Excel2003Option(legacy, "InputTitle"),
                    .Prompt = Excel2003Option(legacy, "InputMessage"),
                    .ErrorTitle = Excel2003Option(legacy, "ErrorTitle"),
                    .Error = Excel2003Option(legacy, "ErrorMessage")
                }
                Select Case kind
                    Case Nothing, "", "Any", "AnyValue" : validation.Type = DataValidationValues.None
                    Case "Whole" : validation.Type = DataValidationValues.Whole
                    Case "Decimal" : validation.Type = DataValidationValues.Decimal
                    Case "List" : validation.Type = DataValidationValues.List
                    Case "Date" : validation.Type = DataValidationValues.Date
                    Case "Time" : validation.Type = DataValidationValues.Time
                    Case "TextLength" : validation.Type = DataValidationValues.TextLength
                    Case "Custom" : validation.Type = DataValidationValues.Custom
                    Case Else : Throw New NotSupportedException($"Unsupported Excel XML Spreadsheet validation type '{kind}'.")
                End Select
                Select Case Excel2003Option(legacy, "ErrorStyle")
                    Case "Warning" : validation.ErrorStyle = DataValidationErrorStyleValues.Warning
                    Case "Information" : validation.ErrorStyle = DataValidationErrorStyleValues.Information
                End Select
                Dim qualifier = Excel2003Option(legacy, "Qualifier")
                If qualifier IsNot Nothing Then validation.Operator = New EnumValue(Of DataValidationOperatorValues) With {.InnerText = Excel2003RuleOperator(qualifier)}
                Dim first = Excel2003RuleFormula(If(Excel2003Option(legacy, "Value"), Excel2003Option(legacy, "Min")), appliesTo)
                Dim second = Excel2003RuleFormula(Excel2003Option(legacy, "Max"), appliesTo)
                If first IsNot Nothing Then validation.Formula1 = New Formula1(first)
                If second IsNot Nothing Then validation.Formula2 = New Formula2(second)
                validations.AppendChild(validation)
            Next
            If validations.HasChildren Then
                validations.Count = CUInt(validations.ChildElements.Count)
                worksheet.AppendChild(validations)
            End If
        End Sub

        Private Shared Function Excel2003Option(element As XElement, name As String) As String
            Return CStr(element?.Element(Excel2003Options + name))
        End Function

        Private Shared Function Excel2003RuleAddresses(rule As XElement) As String
            Dim range = Excel2003Option(rule, "Range")
            If String.IsNullOrWhiteSpace(range) Then Throw New InvalidDataException("An Excel XML Spreadsheet rule has no cell range.")
            Dim addresses = range.Split(","c).Select(Function(part) ConvertExcel2003Formula("=" & part.Trim(), 1, 1).Replace("$", ""))
            Return String.Join(" ", addresses)
        End Function

        Private Shared Function Excel2003RuleFormula(value As String, appliesTo As String) As String
            If String.IsNullOrWhiteSpace(value) Then Return Nothing
            Dim first = appliesTo.Split(" "c, ":"c)(0)
            Dim anchor As New ExcelCell(Nothing, first, ExcelCell.ValueTypes.All)
            Return ConvertExcel2003Formula(If(value.StartsWith("=", StringComparison.Ordinal), value, "=" & value), anchor.RowIndex + 1, anchor.ColumnIndex + 1)
        End Function

        Private Shared Function Excel2003RuleOperator(value As String) As String
            Select Case value
                Case "Greater" : Return "greaterThan"
                Case "GreaterOrEqual" : Return "greaterThanOrEqual"
                Case "Less" : Return "lessThan"
                Case "LessOrEqual" : Return "lessThanOrEqual"
                Case "Between", "NotBetween", "Equal", "NotEqual" : Return LowerInitial(value)
                Case Else : Throw New NotSupportedException($"Unsupported Excel XML Spreadsheet rule operator '{value}'.")
            End Select
        End Function

        Private Shared Function ReadExcel2003DifferentialStyle(source As XElement) As DifferentialFormat
            Dim result As New DifferentialFormat()
            Dim css = If(CStr(source?.Attribute("Style")), Excel2003Attribute(source, "Style"))
            If String.IsNullOrWhiteSpace(css) Then Return result
            Dim font As New Font()
            For Each item In css.Split(";"c)
                Dim colon = item.IndexOf(":"c)
                If colon < 0 Then Continue For
                Dim key = item.Substring(0, colon).Trim().ToLowerInvariant()
                Dim value = item.Substring(colon + 1).Trim().ToLowerInvariant()
                Select Case key
                    Case "color"
                        Dim color = Excel2003CssColor(value)
                        If color IsNot Nothing Then font.Color = New Color With {.Rgb = color}
                    Case "font-weight"
                        Dim weight As Integer
                        font.Bold = New Bold With {.Val = value = "bold" OrElse
                            (Integer.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, weight) AndAlso weight >= 600)}
                    Case "font-style"
                        font.Italic = New Italic With {.Val = value = "italic" OrElse value = "oblique"}
                    Case "text-underline-style"
                        font.Underline = New Underline With {.Val = If(value = "double", UnderlineValues.Double,
                            If(value = "none", UnderlineValues.None, UnderlineValues.Single))}
                    Case "text-line-through"
                        font.Strike = New Strike With {.Val = value <> "none"}
                    Case "background", "background-color"
                        Dim color = Excel2003CssColor(value)
                        If color IsNot Nothing Then result.Fill = New Fill(New PatternFill(New BackgroundColor With {.Rgb = color}))
                End Select
            Next
            If font.HasChildren Then result.Font = font
            Return result
        End Function

        Private Shared Function Excel2003CssColor(value As String) As String
            If value.StartsWith("#", StringComparison.Ordinal) Then Return Excel2003Color(value)
            Dim color = System.Drawing.Color.FromName(value)
            If color.IsKnownColor AndAlso Not color.IsSystemColor Then Return "FF" & (color.ToArgb() And &HFFFFFF).ToString("X6", CultureInfo.InvariantCulture)
            Return Nothing
        End Function

        Private Shared Sub AppendExcel2003CellLink(part As WorksheetPart, links As Hyperlinks, cell As XElement, address As String)
            Dim href = XmlStyleValue(cell, "HRef")
            If String.IsNullOrWhiteSpace(href) Then Return
            Dim link As New Hyperlink With {.Reference = address, .Tooltip = Excel2003Attribute(cell, "HRefScreenTip")}
            If href.StartsWith("#", StringComparison.Ordinal) Then
                link.Location = href.Substring(1)
            Else
                Dim target As Uri = Nothing
                If Not Uri.TryCreate(href, UriKind.RelativeOrAbsolute, target) Then Throw New InvalidDataException("Invalid Excel XML Spreadsheet hyperlink.")
                link.Id = part.AddHyperlinkRelationship(target, True).Id
            End If
            links.AppendChild(link)
        End Sub

    End Class

End Namespace
