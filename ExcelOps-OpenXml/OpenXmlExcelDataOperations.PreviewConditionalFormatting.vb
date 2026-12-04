Imports DocumentFormat.OpenXml.Spreadsheet
Imports Excel2010 = DocumentFormat.OpenXml.Office2010.Excel
Imports OfficeExcel = DocumentFormat.OpenXml.Office.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function ReadPreviewConditionalRules(worksheet As Worksheet, sheetName As String,
                                                     intersects As Func(Of ExcelRange, Boolean)) As PreviewConditionalRule()
            Dim result As New List(Of PreviewConditionalRule)
            For Each group In worksheet.Elements(Of ConditionalFormatting)()
                Dim ranges = PreviewConditionalRanges(sheetName, group.SequenceOfReferences?.InnerText, intersects)
                If ranges Is Nothing Then Return Array.Empty(Of PreviewConditionalRule)()
                If ranges.Length = 0 Then Continue For

                For Each rule In group.Elements(Of ConditionalFormattingRule)()
                    Dim matches = PreviewConditionalMatcher(rule)
                    Dim style = If(matches IsNot Nothing AndAlso If(rule.FormatId?.Value, 0UI) <= Integer.MaxValue, ConditionalRuleStyle(rule), Nothing)
                    If rule.FormatId IsNot Nothing AndAlso style Is Nothing Then matches = Nothing
                    result.Add(New PreviewConditionalRule(ranges, If(rule.Priority?.Value, Integer.MaxValue),
                        matches, style, If(rule.StopIfTrue?.Value, False)))
                Next
            Next

            For Each extension In worksheet.Elements(Of WorksheetExtensionList)()
                For Each group In extension.Descendants(Of Excel2010.ConditionalFormatting)()
                    Dim ranges = PreviewConditionalRanges(sheetName, group.GetFirstChild(Of OfficeExcel.ReferenceSequence)()?.InnerText, intersects)
                    If ranges Is Nothing Then Return Array.Empty(Of PreviewConditionalRule)()
                    If ranges.Length = 0 Then Continue For

                    For Each rule In group.Elements(Of Excel2010.ConditionalFormattingRule)()
                        result.Add(New PreviewConditionalRule(ranges, If(rule.Priority?.Value, Integer.MinValue), Nothing, Nothing, False))
                    Next
                Next
            Next
            Return result.OrderBy(Function(item) item.Priority).ToArray()
        End Function

        Private Shared Function PreviewConditionalRanges(sheetName As String, references As String,
                                                         intersects As Func(Of ExcelRange, Boolean)) As ExcelRange()
            If String.IsNullOrWhiteSpace(references) Then Return Array.Empty(Of ExcelRange)()
            Try
                Return references.Split(CType(Nothing, Char()), StringSplitOptions.RemoveEmptyEntries).
                    Select(Function(reference) New ExcelRange(sheetName, reference)).Where(intersects).ToArray()
            Catch ex As ArgumentException
                ' An unreadable scope may overlap any visible cell. Use base formatting for this viewport.
                Return Nothing
            End Try
        End Function

        Private Shared Function PreviewConditionalMatcher(rule As ConditionalFormattingRule) As Func(Of Object, Boolean)
            If If(rule.Type?.Value, ConditionalFormatValues.Expression) <> ConditionalFormatValues.CellIs OrElse
                rule.ChildElements.Any(Function(child) Not TypeOf child Is Formula) Then Return Nothing
            Dim operation = ParseStyleEnum(Of ExcelRuleOperator)(rule.Operator?.InnerText)
            If Not operation.HasValue Then Return Nothing

            Dim formulas = rule.Elements(Of Formula)().Select(Function(node) node.Text).ToArray()
            Dim requiresSecond = operation.Value = ExcelRuleOperator.Between OrElse operation.Value = ExcelRuleOperator.NotBetween
            If formulas.Length <> If(requiresSecond, 2, 1) Then Return Nothing
            Dim first As Object = Nothing
            Dim second As Object = Nothing
            If Not TryReadConditionalLiteral(formulas(0), first) OrElse
                (requiresSecond AndAlso Not TryReadConditionalLiteral(formulas(1), second)) Then Return Nothing

            Return Function(value) CompareConditionalLiterals(value, first, second, operation.Value)
        End Function

        Private Shared Function ReadPreviewConditionalStyle(rules As PreviewConditionalRule(), row As Integer, column As Integer, value As Object,
                                                            styles As Stylesheet, styleIndex As UInteger) As ExcelCellFormatting
            Dim matched As List(Of DifferentialFormat) = Nothing
            For Each item In rules
                If Not item.Ranges.Any(Function(range) CellIsInRange(row, column, range)) Then Continue For
                ' An unresolved rule can change these styles or stop lower-priority rules.
                If item.Matches Is Nothing Then Return Nothing
                If Not item.Matches(value) Then Continue For
                If item.Style IsNot Nothing Then
                    If matched Is Nothing Then matched = New List(Of DifferentialFormat)
                    matched.Add(item.Style)
                End If
                If item.StopIfTrue Then Exit For
            Next
            If matched Is Nothing Then Return Nothing

            Dim result = ReadStoredCellFormatting(styles, styleIndex)
            For index = matched.Count - 1 To 0 Step -1
                OverlayRuleStyle(result, matched(index))
            Next
            Return result
        End Function

        Private NotInheritable Class PreviewConditionalRule
            Friend ReadOnly Ranges As ExcelRange()
            Friend ReadOnly Priority As Integer
            Friend ReadOnly Matches As Func(Of Object, Boolean)
            Friend ReadOnly Style As DifferentialFormat
            Friend ReadOnly StopIfTrue As Boolean

            Friend Sub New(ranges As ExcelRange(), priority As Integer, matches As Func(Of Object, Boolean),
                           style As DifferentialFormat, stopIfTrue As Boolean)
                Me.Ranges = ranges
                Me.Priority = priority
                Me.Matches = matches
                Me.Style = style
                Me.StopIfTrue = stopIfTrue
            End Sub
        End Class

    End Class

End Namespace
