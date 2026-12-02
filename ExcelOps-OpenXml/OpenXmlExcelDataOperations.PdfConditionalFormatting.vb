Imports System.Globalization
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Spreadsheet
Imports ExcelNumberFormat
Imports SkiaSharp

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class PdfWorksheet
            Private ReadOnly _conditionalRules As New List(Of PdfConditionalRule)
            Private _hasConditionalRules As Boolean
            Private _conditionalLoaded As Boolean
            Private Shared ReadOnly ConditionalReference As New Regex("\A(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})\z", RegexOptions.CultureInvariant)
            Private Shared ReadOnly ConditionalComparison As New Regex("\A\s*(.*?)\s*(<=|>=|<>|=|<|>)\s*(.*?)\s*\z", RegexOptions.CultureInvariant)

            Private Sub LoadConditionalRules()
                If _conditionalLoaded Then Return
                _conditionalLoaded = True
                Dim worksheet = _part.Worksheet
                For Each formatting In worksheet.Elements(Of ConditionalFormatting)()
                    Dim references = If(formatting.SequenceOfReferences?.InnerText, "").Split({" "c, ChrW(9), ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries)
                    Dim ranges = references.Select(Function(reference) New ExcelRange(_name, reference)).ToArray()
                    If ranges.Length = 0 Then Continue For
                    For Each rule In formatting.Elements(Of ConditionalFormattingRule)()
                        _conditionalRules.Add(New PdfConditionalRule With {.Ranges = ranges, .Rule = rule})
                    Next
                Next
                _conditionalRules.Sort(Function(first, second) If(first.Rule.Priority?.Value, Integer.MaxValue).CompareTo(If(second.Rule.Priority?.Value, Integer.MaxValue)))
                _hasConditionalRules = _conditionalRules.Count > 0
                ReadExtendedConditionalRules(worksheet)
            End Sub

            Private Sub ReadExtendedConditionalRules(worksheet As Worksheet)
                Const extendedNamespace As String = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
                Dim bars As New Dictionary(Of String, PdfConditionalRule)(StringComparer.OrdinalIgnoreCase)
                For Each entry In _conditionalRules.Where(Function(rule) rule.Rule.GetFirstChild(Of DataBar)() IsNot Nothing)
                    Dim id = entry.Rule.Descendants().FirstOrDefault(Function(element) element.LocalName = "id" AndAlso element.NamespaceUri = extendedNamespace)?.InnerText
                    If Not String.IsNullOrEmpty(id) Then bars(id) = entry
                Next
                For Each rule In worksheet.Descendants().Where(Function(element) element.LocalName = "cfRule" AndAlso element.NamespaceUri = extendedNamespace)
                    Dim id = XmlAttributeText(rule, "id")
                    Dim standard As PdfConditionalRule = Nothing
                    Dim bar = rule.ChildElements.FirstOrDefault(Function(element) element.LocalName = "dataBar" AndAlso element.NamespaceUri = extendedNamespace)
                    If id Is Nothing OrElse Not bars.TryGetValue(id, standard) OrElse bar Is Nothing Then
                        _settings.Unsupported($"Sheet '{_name}' contains an extended conditional formatting rule without a supported fallback.")
                        Continue For
                    End If
                    standard.ExtendedBar = bar
                    If XmlAttributeText(bar, "border") = "1" OrElse XmlAttributeText(bar, "direction") = "rightToLeft" OrElse
                       bar.ChildElements.Any(Function(element) element.LocalName <> "cfvo") Then
                        _settings.Report($"Sheet '{_name}' approximates extended data-bar borders, direction, or colors.")
                    End If
                Next
            End Sub

            Private Shared Function XmlAttributeText(element As DocumentFormat.OpenXml.OpenXmlElement, localName As String) As String
                If element Is Nothing Then Return Nothing
                For Each attribute In element.GetAttributes()
                    If attribute.LocalName = localName AndAlso String.IsNullOrEmpty(attribute.NamespaceUri) Then Return attribute.Value
                Next
                Return Nothing
            End Function

            Private Shared Function BarPercentage(bar As DocumentFormat.OpenXml.OpenXmlElement, name As String, fallback As UInteger) As Double
                Dim value As UInteger
                If Not UInteger.TryParse(XmlAttributeText(bar, name), NumberStyles.None, CultureInfo.InvariantCulture, value) Then value = fallback
                Return Math.Min(100UI, value) / 100.0
            End Function

            Private Function ConditionalCell(row As Integer, column As Integer, value As Object, style As PdfCellStyle) As PdfConditionalCell
                Dim result As New PdfConditionalCell With {.Style = style, .ShowValue = True}
                If Not _hasConditionalRules Then Return result
                Dim applied As New HashSet(Of String)(StringComparer.Ordinal)
                For Each entry In _conditionalRules
                    If Not entry.Ranges.Any(Function(area) ContainsPrintCell(area, row, column)) Then Continue For
                    Dim rule = entry.Rule
                    Dim kind = If(rule.Type?.Value, ConditionalFormatValues.Expression)
                    If kind = ConditionalFormatValues.ColorScale OrElse kind = ConditionalFormatValues.DataBar OrElse kind = ConditionalFormatValues.IconSet Then
                        If TypeOf value Is Double Then ApplyConditionalVisual(entry, CDbl(value), applied, result)
                    ElseIf ConditionalMatches(entry, kind, row, column, value) Then
                        If rule.FormatId IsNot Nothing Then
                            Dim format = _styles?.DifferentialFormats?.Elements(Of DifferentialFormat)().ElementAtOrDefault(CInt(rule.FormatId.Value))
                            If format IsNot Nothing Then
                                If result.Style Is style Then result.Style = style.Copy()
                                For Each propertyElement In If(format.GetFirstChild(Of Font)()?.ChildElements.AsEnumerable(), Enumerable.Empty(Of DocumentFormat.OpenXml.OpenXmlElement)())
                                    If Not applied.Add("font " & propertyElement.LocalName) Then Continue For
                                    Dim change As New Font()
                                    change.Append(propertyElement.CloneNode(True))
                                    ApplyPdfFont(result.Style, change)
                                Next
                                If format.GetFirstChild(Of Fill)() IsNot Nothing AndAlso applied.Add("fill") Then
                                    Dim fill = format.GetFirstChild(Of Fill)()
                                    result.Fill = If(PdfFill(fill), PdfColor(fill.PatternFill?.BackgroundColor))
                                End If
                                If format.GetFirstChild(Of Border)() IsNot Nothing AndAlso applied.Add("border") Then result.Style.Border = format.GetFirstChild(Of Border)()
                                Dim number = format.GetFirstChild(Of NumberingFormat)()?.FormatCode?.Value
                                If number IsNot Nothing AndAlso applied.Add("number") Then result.NumberFormat = New NumberFormat(number)
                            End If
                        End If
                        If If(rule.StopIfTrue?.Value, False) Then Exit For
                    End If
                Next
                Return result
            End Function

            Private Shared Function ContainsPrintCell(area As ExcelRange, row As Integer, column As Integer) As Boolean
                Return row >= area.AddressStart.RowIndex AndAlso row <= area.AddressEnd.RowIndex AndAlso
                       column >= area.AddressStart.ColumnIndex AndAlso column <= area.AddressEnd.ColumnIndex
            End Function

            Private Function ConditionalMatches(entry As PdfConditionalRule, kind As ConditionalFormatValues, row As Integer, column As Integer, value As Object) As Boolean
                Dim rule = entry.Rule
                Dim text = If(value?.ToString(), String.Empty)
                Dim target = If(rule.Text?.Value, String.Empty)
                If kind = ConditionalFormatValues.ContainsText Then Return text.IndexOf(target, StringComparison.OrdinalIgnoreCase) >= 0
                If kind = ConditionalFormatValues.NotContainsText Then Return text.IndexOf(target, StringComparison.OrdinalIgnoreCase) < 0
                If kind = ConditionalFormatValues.BeginsWith Then Return text.StartsWith(target, StringComparison.OrdinalIgnoreCase)
                If kind = ConditionalFormatValues.EndsWith Then Return text.EndsWith(target, StringComparison.OrdinalIgnoreCase)
                If kind = ConditionalFormatValues.ContainsBlanks Then Return String.IsNullOrWhiteSpace(text)
                If kind = ConditionalFormatValues.NotContainsBlanks Then Return Not String.IsNullOrWhiteSpace(text)
                If kind = ConditionalFormatValues.ContainsErrors Then Return TypeOf value Is FormulaError
                If kind = ConditionalFormatValues.NotContainsErrors Then Return Not TypeOf value Is FormulaError
                If kind = ConditionalFormatValues.Expression OrElse kind = ConditionalFormatValues.CellIs Then
                    Dim formulas = rule.Elements(Of Formula)().Select(Function(formula) formula.Text.TrimStart("="c)).ToArray()
                    Dim origin = entry.Ranges(0).AddressStart
                    Dim failures As Boolean
                    If kind = ConditionalFormatValues.Expression AndAlso formulas.Length = 1 Then
                        Dim comparison = ConditionalComparison.Match(formulas(0))
                        If comparison.Success Then
                            Dim left = ConditionalOperand(comparison.Groups(1).Value, origin, row, column, failures)
                            Dim right = ConditionalOperand(comparison.Groups(3).Value, origin, row, column, failures)
                            If Not failures Then
                                Dim compared = ConditionalCompare(left, right)
                                Select Case comparison.Groups(2).Value
                                    Case "=" : Return compared = 0
                                    Case "<>" : Return compared <> 0
                                    Case ">" : Return compared > 0
                                    Case "<" : Return compared < 0
                                    Case ">=" : Return compared >= 0
                                    Case "<=" : Return compared <= 0
                                End Select
                            End If
                        Else
                            Dim operand = ConditionalOperand(formulas(0), origin, row, column, failures)
                            If Not failures Then Return If(TypeOf operand Is Boolean, CBool(operand), TypeOf operand Is Double AndAlso CDbl(operand) <> 0)
                        End If
                    ElseIf kind = ConditionalFormatValues.CellIs AndAlso formulas.Length >= 1 Then
                        If value Is Nothing OrElse TypeOf value Is FormulaError Then Return False
                        Dim first = ConditionalOperand(formulas(0), origin, row, column, failures)
                        Dim operation = rule.Operator?.Value
                        Dim compared = ConditionalCompare(value, first)
                        If Not failures Then
                            If operation = ConditionalFormattingOperatorValues.Equal Then Return compared = 0
                            If operation = ConditionalFormattingOperatorValues.NotEqual Then Return compared <> 0
                            If operation = ConditionalFormattingOperatorValues.GreaterThan Then Return compared > 0
                            If operation = ConditionalFormattingOperatorValues.LessThan Then Return compared < 0
                            If operation = ConditionalFormattingOperatorValues.GreaterThanOrEqual Then Return compared >= 0
                            If operation = ConditionalFormattingOperatorValues.LessThanOrEqual Then Return compared <= 0
                            If formulas.Length = 2 AndAlso (operation = ConditionalFormattingOperatorValues.Between OrElse operation = ConditionalFormattingOperatorValues.NotBetween) Then
                                Dim last = ConditionalOperand(formulas(1), origin, row, column, failures)
                                If Not failures Then
                                    Dim between = compared >= 0 AndAlso ConditionalCompare(value, last) <= 0
                                    Return If(operation = ConditionalFormattingOperatorValues.Between, between, Not between)
                                End If
                            End If
                        End If
                    End If
                End If
                _settings.Unsupported($"Sheet '{_name}' contains an unsupported conditional formatting rule (priority {rule.Priority?.Value}, {kind}).")
                Return False
            End Function

            Private Function ConditionalOperand(expression As String, origin As ExcelCell, row As Integer, column As Integer, ByRef failed As Boolean) As Object
                Dim term = expression.Trim()
                Dim number As Double
                If Double.TryParse(term, NumberStyles.Float, CultureInfo.InvariantCulture, number) Then Return number
                If String.Equals(term, "TRUE", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(term, "TRUE()", StringComparison.OrdinalIgnoreCase) Then Return True
                If String.Equals(term, "FALSE", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(term, "FALSE()", StringComparison.OrdinalIgnoreCase) Then Return False
                If term.Length > 1 AndAlso term(0) = """"c AndAlso term(term.Length - 1) = """"c Then
                    Return term.Substring(1, term.Length - 2).Replace("""""", """")
                End If
                Dim reference = ConditionalReference.Match(term)
                If reference.Success Then
                    Dim address = ChartCellCoordinates(reference.Groups(2).Value & reference.Groups(4).Value)
                    Dim targetRow = address.Row + If(reference.Groups(3).Value = "$", 0, row - origin.RowIndex)
                    Dim targetColumn = address.Column + If(reference.Groups(1).Value = "$", 0, column - origin.ColumnIndex)
                    If targetRow < 0 OrElse targetRow >= RowCount OrElse targetColumn < 0 OrElse targetColumn >= ColumnCount Then
                        failed = True
                        Return Nothing
                    End If
                    Dim cell = _owner.GetCell(_name, targetRow, targetColumn)
                    Dim value = CellValue(targetRow, targetColumn, cell)
                    If TypeOf value Is FormulaError OrElse (value Is Nothing AndAlso IsMissingFormulaResult(cell)) Then failed = True
                    Return value
                End If
                failed = True
                Return Nothing
            End Function

            Private Shared Function ConditionalCompare(left As Object, right As Object) As Integer
                If (TypeOf left Is Double OrElse left Is Nothing) AndAlso (TypeOf right Is Double OrElse right Is Nothing) Then
                    Return Convert.ToDouble(left, CultureInfo.InvariantCulture).CompareTo(Convert.ToDouble(right, CultureInfo.InvariantCulture))
                End If
                Return StringComparer.OrdinalIgnoreCase.Compare(Convert.ToString(left, CultureInfo.InvariantCulture), Convert.ToString(right, CultureInfo.InvariantCulture))
            End Function

            Private Sub ApplyConditionalVisual(entry As PdfConditionalRule, value As Double, applied As HashSet(Of String), ByRef cell As PdfConditionalCell)
                Dim scale = entry.Rule.GetFirstChild(Of ColorScale)()
                Dim bar = entry.Rule.GetFirstChild(Of DataBar)()
                Dim icons = entry.Rule.GetFirstChild(Of IconSet)()
                Dim visual As DocumentFormat.OpenXml.OpenXmlCompositeElement = If(CType(scale, DocumentFormat.OpenXml.OpenXmlCompositeElement), If(CType(bar, DocumentFormat.OpenXml.OpenXmlCompositeElement), icons))
                If visual Is Nothing Then Return
                Dim stops = visual.Elements(Of ConditionalFormatValueObject)().ToArray()
                Dim thresholds(stops.Length - 1) As Double
                For index = 0 To stops.Length - 1
                    Dim boundary = Threshold(entry, stops(index))
                    If Not boundary.HasValue Then Return
                    thresholds(index) = boundary.Value
                Next
                If scale IsNot Nothing AndAlso (thresholds.Length = 2 OrElse thresholds.Length = 3) AndAlso applied.Add("fill") Then
                    Dim colors = scale.Elements(Of Color)().Select(Function(color) If(PdfColor(color), SKColors.White)).ToArray()
                    If colors.Length <> thresholds.Length Then Return
                    Dim band = If(thresholds.Length = 3 AndAlso value > thresholds(1), 1, 0)
                    Dim amount = Fraction(value, thresholds(band), thresholds(band + 1))
                    cell.Fill = InterpolateColor(colors(band), colors(band + 1), amount)
                ElseIf bar IsNot Nothing AndAlso thresholds.Length = 2 AndAlso applied.Add("bar") Then
                    Dim minLength = BarPercentage(entry.ExtendedBar, "minLength", If(bar.MinLength?.Value, 10UI))
                    Dim maxLength = BarPercentage(entry.ExtendedBar, "maxLength", If(bar.MaxLength?.Value, 90UI))
                    Dim proportion = Fraction(value, thresholds(0), thresholds(1))
                    If thresholds(0) < 0 AndAlso XmlAttributeText(entry.ExtendedBar, "axisPosition") <> "none" Then
                        Dim zero = Fraction(0, thresholds(0), thresholds(1))
                        cell.BarStart = Math.Min(zero, proportion)
                        cell.Bar = Math.Abs(proportion - zero) * maxLength
                    Else
                        cell.Bar = minLength + (maxLength - minLength) * proportion
                    End If
                    cell.BarGradient = XmlAttributeText(entry.ExtendedBar, "gradient") <> "0" AndAlso XmlAttributeText(entry.ExtendedBar, "gradient") <> "false"
                    cell.BarColor = If(PdfColor(bar.GetFirstChild(Of Color)()), New SKColor(99, 142, 198))
                    cell.ShowValue = cell.ShowValue AndAlso If(bar.ShowValue?.Value, True)
                ElseIf icons IsNot Nothing AndAlso thresholds.Length >= 3 AndAlso thresholds.Length <= 5 AndAlso applied.Add("icon") Then
                    Dim level = 0
                    For index = 1 To thresholds.Length - 1
                        If value > thresholds(index) OrElse (value = thresholds(index) AndAlso If(stops(index).GreaterThanOrEqual?.Value, True)) Then level = index
                    Next
                    If If(icons.Reverse?.Value, False) Then level = thresholds.Length - 1 - level
                    cell.Icon = level / (thresholds.Length - 1.0)
                    cell.IconKind = If(icons.IconSetValue?.Value, IconSetValues.ThreeTrafficLights1).ToString()
                    _settings.Report($"Sheet '{_name}' uses simplified conditional-format icon artwork.")
                    cell.ShowValue = cell.ShowValue AndAlso If(icons.ShowValue?.Value, True)
                End If
            End Sub

            Private Function Threshold(entry As PdfConditionalRule, stopValue As ConditionalFormatValueObject) As Double?
                Dim kind = stopValue.Type?.Value
                Dim number As Double
                If kind = ConditionalFormatValueObjectValues.Number AndAlso Double.TryParse(stopValue.Val?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, number) Then Return number
                If kind = ConditionalFormatValueObjectValues.Formula Then
                    Dim origin = entry.Ranges(0).AddressStart
                    Dim failed As Boolean
                    Dim result = ConditionalOperand(If(stopValue.Val?.Value, "").TrimStart("="c), origin, origin.RowIndex, origin.ColumnIndex, failed)
                    If Not failed AndAlso TypeOf result Is Double Then Return CDbl(result)
                End If
                If entry.Values Is Nothing Then
                    entry.Values = _cells.SelectMany(Function(row) row).Where(Function(cell) entry.Ranges.Any(Function(area) ContainsPrintCell(area, cell.RowIndex, cell.ColumnIndex))).
                        Select(Function(cell) CellValue(cell.RowIndex, cell.ColumnIndex, cell.Value)).OfType(Of Double)().OrderBy(Function(value) value).ToArray()
                End If
                If entry.Values.Length = 0 Then Return Nothing
                Dim smallest = entry.Values(0)
                Dim largest = entry.Values(entry.Values.Length - 1)
                If kind = ConditionalFormatValueObjectValues.Min Then Return smallest
                If kind = ConditionalFormatValueObjectValues.Max Then Return largest
                If Double.TryParse(stopValue.Val?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, number) Then
                    Dim fraction = Math.Max(0, Math.Min(1, number / 100.0))
                    If kind = ConditionalFormatValueObjectValues.Percent Then Return smallest + (largest - smallest) * fraction
                    If kind = ConditionalFormatValueObjectValues.Percentile Then
                        Dim position = fraction * (entry.Values.Length - 1)
                        Dim lower = CInt(Math.Floor(position))
                        Return entry.Values(lower) + (entry.Values(CInt(Math.Ceiling(position))) - entry.Values(lower)) * (position - lower)
                    End If
                End If
                _settings.Unsupported($"Sheet '{_name}' contains an unsupported conditional formatting threshold ({kind}).")
                Return Nothing
            End Function

            Private Shared Function Fraction(value As Double, minimum As Double, maximum As Double) As Double
                If maximum <= minimum Then Return If(value >= maximum, 1, 0)
                Return Math.Max(0, Math.Min(1, (value - minimum) / (maximum - minimum)))
            End Function

            Private Shared Function InterpolateColor(first As SKColor, last As SKColor, amount As Double) As SKColor
                Return New SKColor(CByte(first.Red + (CInt(last.Red) - first.Red) * amount),
                                   CByte(first.Green + (CInt(last.Green) - first.Green) * amount),
                                   CByte(first.Blue + (CInt(last.Blue) - first.Blue) * amount))
            End Function

            Private Shared Sub DrawConditionalVisual(canvas As SKCanvas, box As SKRect, cell As PdfConditionalCell, paint As SKPaint)
                If cell.Bar.GetValueOrDefault() > 0 Then
                    Dim width = Math.Max(0, box.Width - 2)
                    Dim left = box.Left + 1 + CSng(width * cell.BarStart)
                    Dim length = CSng(width * cell.Bar.Value)
                    paint.Color = cell.BarColor
                    Using gradient = If(cell.BarGradient,
                        SKShader.CreateLinearGradient(New SKPoint(left, 0), New SKPoint(left + length, 0),
                            {cell.BarColor, InterpolateColor(cell.BarColor, SKColors.White, 0.85)}, Nothing, SKShaderTileMode.Clamp),
                        Nothing)
                        paint.Shader = gradient
                        canvas.DrawRect(left, box.Top + 1, length, Math.Max(0, box.Height - 2), paint)
                        paint.Shader = Nothing
                    End Using
                End If
                If Not cell.Icon.HasValue Then Return
                Dim radius = Math.Min(4.0F, box.Height / 2)
                Dim center = box.Left + radius + 2
                Dim value = cell.Icon.Value
                paint.Color = If(value > 0.6, New SKColor(99, 160, 51), If(value < 0.4, New SKColor(202, 61, 58), New SKColor(245, 196, 66)))
                If cell.IconKind.IndexOf("arrow", StringComparison.OrdinalIgnoreCase) >= 0 AndAlso (value < 0.4 OrElse value > 0.6) Then
                    Dim direction = If(value > 0.6, -1, 1)
                    Using path As New SKPathBuilder()
                        path.MoveTo(center - radius, box.MidY)
                        path.LineTo(center + radius, box.MidY)
                        path.LineTo(center, box.MidY + direction * radius)
                        path.Close()
                        Using arrow = path.Detach()
                            canvas.DrawPath(arrow, paint)
                        End Using
                    End Using
                    canvas.DrawRect(center - radius / 2, If(direction = -1, box.MidY, box.MidY - radius), radius, radius, paint)
                Else
                    canvas.DrawCircle(center, box.MidY, radius, paint)
                End If
            End Sub

            Private NotInheritable Class PdfConditionalRule
                Friend Ranges As ExcelRange()
                Friend Rule As ConditionalFormattingRule
                Friend Values As Double()
                Friend ExtendedBar As DocumentFormat.OpenXml.OpenXmlElement
            End Class

            Private Structure PdfConditionalCell
                Friend Style As PdfCellStyle
                Friend Fill As SKColor?
                Friend NumberFormat As NumberFormat
                Friend ShowValue As Boolean
                Friend Bar As Double?
                Friend BarStart As Double
                Friend BarGradient As Boolean
                Friend BarColor As SKColor
                Friend Icon As Double?
                Friend IconKind As String
            End Structure
        End Class

    End Class

End Namespace
