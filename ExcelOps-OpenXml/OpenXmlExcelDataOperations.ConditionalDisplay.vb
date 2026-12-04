Imports System.Globalization
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Reads the base style with applicable conditional formatting applied.</summary>
        ''' <param name="cell">Cell whose displayed style is requested.</param>
        ''' <param name="calculateRules">True to evaluate rule formulas and their precedents with the calculation engine.
        ''' False uses stored cell results and supports comparisons with literal rule operands.</param>
        ''' <returns>A detached description of the displayed style.</returns>
        ''' <exception cref="NotSupportedException">The cell has a conditional rule that the selected evaluation mode cannot apply.</exception>
        Public Function GetDisplayedCellFormatting(cell As ExcelCell, Optional calculateRules As Boolean = False) As ExcelCellFormatting
            ValidateAddress(cell)
            ValidateCoordinates(cell.RowIndex, cell.ColumnIndex)
            Using LockWorkbookOperation()
                Dim style = GetCellFormatting(cell)
                Dim rules = ReadConditionalDisplayRules(GetWorksheetPart(cell.SheetName).Worksheet, cell.SheetName)
                Dim calculation As FormulaCalculation = Nothing
                Dim appearance = ResolveConditionalAppearance(rules, cell, calculateRules, calculation, GetThemePalette())
                For index = appearance.Styles.Count - 1 To 0 Step -1
                    OverlayRuleStyle(style, appearance.Styles(index))
                Next
                Return style
            End Using
        End Function

        Private Function ReadConditionalDisplayRules(sheet As Worksheet, name As String) As ConditionalDisplayRule()
            Return sheet.Elements(Of ConditionalFormatting)().SelectMany(
                Function(group)
                    Dim ranges = If(group.SequenceOfReferences?.InnerText, "").Split({" "c}, StringSplitOptions.RemoveEmptyEntries).
                        Select(Function(reference) New ExcelRange(name, reference)).ToArray()
                    Return group.Elements(Of ConditionalFormattingRule)().
                        Select(Function(rule) New ConditionalDisplayRule(ranges, rule, ConditionalRuleStyle(rule)))
                End Function).OrderBy(Function(item) If(item.Rule.Priority?.Value, Integer.MaxValue)).ToArray()
        End Function

        Private Function ResolveConditionalAppearance(rules As ConditionalDisplayRule(), cell As ExcelCell, calculateRules As Boolean,
                                                      ByRef calculation As FormulaCalculation, palette As String()) As ConditionalAppearance
            Dim result As New ConditionalAppearance()
            For Each item In rules
                If Not item.Ranges.Any(Function(range) CellIsInRange(cell.RowIndex, cell.ColumnIndex, range)) Then Continue For
                If item.Visual IsNot Nothing Then
                    If Not ApplyConditionalVisual(item, cell, calculateRules, calculation, palette, result) Then Continue For
                Else
                    If Not ConditionalRuleMatches(item, cell, calculateRules, calculation) Then Continue For
                    If item.Style IsNot Nothing Then result.Styles.Add(item.Style)
                End If
                If If(item.Rule.StopIfTrue?.Value, False) Then Exit For
            Next
            Return result
        End Function

        Private Function ConditionalRuleMatches(item As ConditionalDisplayRule, cell As ExcelCell, calculateRules As Boolean,
                                                ByRef calculation As FormulaCalculation) As Boolean
            Dim rule = item.Rule
            Dim kind = rule.Type?.Value
            If kind <> ConditionalFormatValues.Expression AndAlso kind <> ConditionalFormatValues.CellIs Then
                Throw UnsupportedOperation("Rendering conditional formatting rule " & If(rule.Type?.InnerText, "(unknown)"))
            End If
            Dim formulas = rule.Elements(Of Formula)().Select(Function(node) node.Text).ToArray()
            If formulas.Length = 0 Then Return False
            Dim op = If(ParseStyleEnum(Of ExcelRuleOperator)(rule.Operator?.InnerText), ExcelRuleOperator.Equal)
            If Not calculateRules Then
                If kind = ConditionalFormatValues.Expression Then Throw UnsupportedOperation("Rendering an expression rule without formula evaluation")
                Dim value = ReadCellValue(cell.SheetName, cell.RowIndex, cell.ColumnIndex, GetCell(cell.SheetName, cell.RowIndex, cell.ColumnIndex))
                Dim first = ReadConditionalLiteral(formulas(0))
                Dim second = If(op = ExcelRuleOperator.Between OrElse op = ExcelRuleOperator.NotBetween, ReadConditionalLiteral(formulas.ElementAtOrDefault(1)), Nothing)
                Return CompareConditionalLiterals(value, first, second, op)
            End If
            If calculation Is Nothing Then
                EnsureCalculationEnabled()
                calculation = New FormulaCalculation(Me)
            End If
            Dim firstCell = item.Ranges(0).AddressStart
            Dim expression = RewriteConditionalOperand(formulas(0), cell, firstCell)
            If kind = ConditionalFormatValues.CellIs Then
                Dim address = cell.Address
                If op = ExcelRuleOperator.Between OrElse op = ExcelRuleOperator.NotBetween Then
                    If formulas.Length < 2 Then Return False
                    Dim second = RewriteConditionalOperand(formulas(1), cell, firstCell)
                    expression = "AND(" & address & ">=(" & expression & ")," & address & "<=(" & second & "))"
                    If op = ExcelRuleOperator.NotBetween Then expression = "NOT(" & expression & ")"
                Else
                    expression = address & ConditionalComparisonOperator(op) & "(" & expression & ")"
                End If
            End If
            Dim result = calculation.EvaluateExpression(FormulaParser.Parse(expression), cell)
            If TypeOf result Is Boolean Then Return CBool(result)
            Return TypeOf result Is Double AndAlso CDbl(result) <> 0
        End Function

        Private Function RewriteConditionalOperand(formula As String, cell As ExcelCell, first As ExcelCell) As String
            Return RewriteFormula(OptionalStoredRuleFormula(formula), cell.SheetName, cell.SheetName, Nothing, Nothing, False,
                                  copyRowOffset:=cell.RowIndex - first.RowIndex, copyColumnOffset:=cell.ColumnIndex - first.ColumnIndex)
        End Function

        Private Shared Function ReadConditionalLiteral(formula As String) As Object
            Dim value As Object = Nothing
            If TryReadConditionalLiteral(formula, value) Then Return value
            Throw New NotSupportedException("A conditional rule operand requires formula evaluation.")
        End Function

        Private Shared Function TryReadConditionalLiteral(formula As String, ByRef value As Object) As Boolean
            Dim text = OptionalStoredRuleFormula(formula)
            Dim number As Double
            Dim booleanValue As Boolean
            If Double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, number) Then
                value = number
                Return True
            End If
            If Boolean.TryParse(text, booleanValue) Then
                value = booleanValue
                Return True
            End If
            If text IsNot Nothing AndAlso text.Length >= 2 AndAlso text(0) = """"c AndAlso text(text.Length - 1) = """"c Then
                Dim inner = text.Substring(1, text.Length - 2)
                If Not inner.Replace("""""", "").Contains("""") Then
                    value = inner.Replace("""""", """")
                    Return True
                End If
            End If
            value = Nothing
            Return False
        End Function

        Private Shared Function CompareConditionalLiterals(value As Object, first As Object, second As Object, op As ExcelRuleOperator) As Boolean
            If value Is Nothing OrElse TypeOf value Is FormulaError Then Return False
            Dim start = CompareConditionalValues(value, first)
            If Not start.HasValue Then Return op = ExcelRuleOperator.NotEqual
            Select Case op
                Case ExcelRuleOperator.Between, ExcelRuleOperator.NotBetween
                    Dim finish = CompareConditionalValues(value, second)
                    Dim between = finish.HasValue AndAlso start.Value >= 0 AndAlso finish.Value <= 0
                    Return between = (op = ExcelRuleOperator.Between)
                Case ExcelRuleOperator.Equal : Return start.Value = 0
                Case ExcelRuleOperator.NotEqual : Return start.Value <> 0
                Case ExcelRuleOperator.LessThan : Return start.Value < 0
                Case ExcelRuleOperator.LessThanOrEqual : Return start.Value <= 0
                Case ExcelRuleOperator.GreaterThan : Return start.Value > 0
                Case ExcelRuleOperator.GreaterThanOrEqual : Return start.Value >= 0
                Case Else : Return False
            End Select
        End Function

        Private Shared Function CompareConditionalValues(value As Object, operand As Object) As Integer?
            If TypeOf value Is String AndAlso TypeOf operand Is String Then
                Return StringComparer.OrdinalIgnoreCase.Compare(CStr(value), CStr(operand))
            End If
            If TypeOf value Is Boolean AndAlso TypeOf operand Is Boolean Then Return CBool(value).CompareTo(CBool(operand))
            If TypeOf value Is Double AndAlso TypeOf operand Is Double Then Return CDbl(value).CompareTo(CDbl(operand))
            Return Nothing
        End Function

        Private Shared Function ConditionalComparisonOperator(op As ExcelRuleOperator) As String
            Select Case op
                Case ExcelRuleOperator.Equal : Return "="
                Case ExcelRuleOperator.NotEqual : Return "<>"
                Case ExcelRuleOperator.LessThan : Return "<"
                Case ExcelRuleOperator.LessThanOrEqual : Return "<="
                Case ExcelRuleOperator.GreaterThan : Return ">"
                Case ExcelRuleOperator.GreaterThanOrEqual : Return ">="
                Case Else : Throw New ArgumentOutOfRangeException(NameOf(op))
            End Select
        End Function

        Private NotInheritable Class ConditionalDisplayRule
            Friend ReadOnly Ranges As ExcelRange()
            Friend ReadOnly Rule As ConditionalFormattingRule
            Friend ReadOnly Style As DifferentialFormat
            Friend ReadOnly Visual As ExcelConditionalVisual
            Friend Boundaries As Double()

            Friend Sub New(ranges As ExcelRange(), rule As ConditionalFormattingRule, style As DifferentialFormat)
                Me.Ranges = ranges
                Me.Rule = rule
                Me.Style = style
                Me.Visual = ReadConditionalVisual(rule)
            End Sub
        End Class

    End Class

End Namespace
