Imports System.Globalization
Imports Color = System.Drawing.Color
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function ApplyConditionalVisual(item As ConditionalDisplayRule, cell As ExcelCell, calculateRules As Boolean,
                                                ByRef calculation As FormulaCalculation, palette As String(), appearance As ConditionalAppearance) As Boolean
            Dim number = ReadConditionalNumber(cell, calculateRules, calculation)
            If Not number.HasValue Then Return False
            If item.Boundaries Is Nothing Then
                item.Boundaries = ResolveVisualThresholds(item, calculateRules, calculation)
            End If
            Dim stops = item.Boundaries
            If stops.Length < 2 OrElse stops.Any(Function(value) Double.IsNaN(value)) Then Return False
            For index = 1 To stops.Length - 1
                If stops(index) < stops(index - 1) Then Throw UnsupportedOperation("Rendering a conditional format with descending thresholds")
            Next
            Select Case item.Rule.Type.Value
                Case ConditionalFormatValues.ColorScale
                    Dim colors = item.Visual.Colors.Select(Function(color) CssDesignColor(color, palette)).ToArray()
                    If (stops.Length <> 2 AndAlso stops.Length <> 3) OrElse stops.Length <> colors.Length OrElse colors.Any(Function(color) color Is Nothing) Then
                        Throw UnsupportedOperation("Rendering a conditional color scale with incomplete thresholds or colors")
                    End If
                    Dim band = If(stops.Length = 3 AndAlso number.Value >= stops(1), 1, 0)
                    Dim fraction = ConditionalFraction(number.Value, stops(band), stops(band + 1))
                    Dim colorValue = MixConditionalColors(colors(band), colors(band + 1), fraction)
                    Dim fill = New Fill(New PatternFill(New ForegroundColor With {.Rgb = ToSpreadsheetRgb(colorValue)}) With {.PatternType = PatternValues.Solid})
                    appearance.Styles.Add(New DifferentialFormat With {.Fill = fill})
                Case ConditionalFormatValues.DataBar
                    If appearance.BarColor IsNot Nothing Then Return True
                    If item.Rule.GetFirstChild(Of ExtensionList)() IsNot Nothing Then Throw UnsupportedOperation("Rendering an extended data bar")
                    Dim colorValue = CssDesignColor(item.Visual.Colors.SingleOrDefault(), palette)
                    If stops.Length <> 2 OrElse colorValue Is Nothing Then Throw UnsupportedOperation("Rendering a conditional data bar with incomplete thresholds or color")
                    appearance.BarColor = colorValue
                    appearance.ShowValue = appearance.ShowValue AndAlso item.Visual.ShowValue
                    If stops(0) < 0 Then
                        Dim zero = ConditionalFraction(0, stops(0), System.Math.Max(stops(1), 0)) * 100
                        Dim endPoint = ConditionalFraction(number.Value, stops(0), System.Math.Max(stops(1), 0)) * 100
                        appearance.BarStart = System.Math.Min(zero, endPoint)
                        appearance.BarEnd = System.Math.Max(zero, endPoint)
                    Else
                        appearance.BarEnd = item.Visual.MinimumBarLength +
                            (item.Visual.MaximumBarLength - item.Visual.MinimumBarLength) * ConditionalFraction(number.Value, stops(0), stops(1))
                    End If
                Case ConditionalFormatValues.IconSet
                    If appearance.IconSet IsNot Nothing Then Return True
                    Dim name = If(item.Visual.IconSet, "3TrafficLights1")
                    If Not ClassicIconSets.Contains(name) OrElse stops.Length <> AscW(name(0)) - AscW("0"c) Then
                        Throw UnsupportedOperation("Rendering a conditional icon set with incomplete thresholds")
                    End If
                    Dim icon = 0
                    For index = 1 To stops.Length - 1
                        If number.Value > stops(index) OrElse (number.Value = stops(index) AndAlso item.Visual.Thresholds(index).IncludeEqual) Then icon = index
                    Next
                    If item.Visual.ReverseIcons Then icon = stops.Length - 1 - icon
                    appearance.IconSet = name
                    appearance.IconIndex = icon
                    appearance.ShowValue = appearance.ShowValue AndAlso item.Visual.ShowValue
            End Select
            Return True
        End Function

        Private Function ResolveVisualThresholds(item As ConditionalDisplayRule, calculateRules As Boolean, ByRef calculation As FormulaCalculation) As Double()
            Dim values As New List(Of Double)
            Dim needsValues = item.Visual.Thresholds.Any(Function(value) value.Kind <> ExcelConditionalThresholdKind.Num AndAlso value.Kind <> ExcelConditionalThresholdKind.Formula)
            Dim origin = item.Ranges(0).AddressStart
            If needsValues Then
                Dim part = GetWorksheetPart(origin.SheetName)
                For Each entry In EnumerateWorksheetCells(GetSheetData(part))
                    If Not item.Ranges.Any(Function(range) CellIsInRange(entry.RowIndex, entry.ColumnIndex, range)) Then Continue For
                    Dim address As New ExcelCell(origin.SheetName, entry.RowIndex, entry.ColumnIndex, ExcelCell.ValueTypes.All)
                    Dim number = ReadConditionalNumber(address, calculateRules, calculation)
                    If number.HasValue Then values.Add(number.Value)
                Next
                If values.Count = 0 Then Return Array.Empty(Of Double)()
                values.Sort()
            End If
            Dim results(item.Visual.Thresholds.Count - 1) As Double
            For index = 0 To results.Length - 1
                Dim threshold = item.Visual.Thresholds(index)
                Select Case threshold.Kind
                    Case ExcelConditionalThresholdKind.Min : results(index) = values(0)
                    Case ExcelConditionalThresholdKind.Max : results(index) = values(values.Count - 1)
                    Case ExcelConditionalThresholdKind.Formula
                        If Not calculateRules Then Throw UnsupportedOperation("Rendering a formula-based visual threshold without formula evaluation")
                        If calculation Is Nothing Then
                            EnsureCalculationEnabled()
                            calculation = New FormulaCalculation(Me)
                        End If
                        Dim evaluated = calculation.EvaluateExpression(FormulaParser.Parse(OptionalStoredRuleFormula(threshold.Value)), origin)
                        results(index) = If(TypeOf evaluated Is Double, CDbl(evaluated), Double.NaN)
                    Case Else
                        Dim number As Double
                        If Not Double.TryParse(threshold.Value, NumberStyles.Float, CultureInfo.InvariantCulture, number) Then
                            Throw UnsupportedOperation("Rendering an invalid numeric conditional threshold")
                        End If
                        If threshold.Kind = ExcelConditionalThresholdKind.Percent Then
                            number = values(0) + (values(values.Count - 1) - values(0)) * number / 100
                        ElseIf threshold.Kind = ExcelConditionalThresholdKind.Percentile Then
                            Dim position = System.Math.Min(1, System.Math.Max(0, number / 100)) * (values.Count - 1)
                            Dim first = CInt(System.Math.Floor(position))
                            Dim last = System.Math.Min(first + 1, values.Count - 1)
                            number = values(first) + (values(last) - values(first)) * (position - first)
                        End If
                        results(index) = number
                End Select
            Next
            Return results
        End Function

        Private Function ReadConditionalNumber(cell As ExcelCell, calculateRules As Boolean, ByRef calculation As FormulaCalculation) As Double?
            Dim stored = GetCell(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
            Dim value As Object
            If calculateRules AndAlso IsMissingFormulaResult(stored) Then
                If calculation Is Nothing Then
                    EnsureCalculationEnabled()
                    calculation = New FormulaCalculation(Me)
                End If
                value = calculation.ReadCell(cell.SheetName, cell.RowIndex, cell.ColumnIndex)
            Else
                value = ReadCellValue(cell.SheetName, cell.RowIndex, cell.ColumnIndex, stored)
            End If
            Return If(TypeOf value Is Double, CType(CDbl(value), Double?), Nothing)
        End Function

        Private Shared Function CssDesignColor(color As ExcelStyleColor, palette As String()) As String
            Return If(color Is Nothing, Nothing, ResolveColor(WriteStyleColor(New DocumentFormat.OpenXml.Spreadsheet.Color(), color), palette))
        End Function

        Private Shared Function ConditionalFraction(value As Double, minimum As Double, maximum As Double) As Double
            If minimum = maximum Then Return If(value >= maximum, 1, 0)
            Return System.Math.Min(1, System.Math.Max(0, (value - minimum) / (maximum - minimum)))
        End Function

        Private Shared Function MixConditionalColors(first As String, second As String, fraction As Double) As Color
            Dim a = Integer.Parse(first.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
            Dim b = Integer.Parse(second.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
            Dim r = MixConditionalChannel((a >> 16) And 255, (b >> 16) And 255, fraction)
            Dim g = MixConditionalChannel((a >> 8) And 255, (b >> 8) And 255, fraction)
            Dim blue = MixConditionalChannel(a And 255, b And 255, fraction)
            Return Color.FromArgb(r, g, blue)
        End Function

        Private Shared Function MixConditionalChannel(first As Integer, second As Integer, fraction As Double) As Integer
            Return CInt(System.Math.Round(first + (second - first) * fraction, MidpointRounding.AwayFromZero))
        End Function

        Private NotInheritable Class ConditionalAppearance
            Friend ReadOnly Styles As New List(Of DifferentialFormat)
            Friend BarStart As Double
            Friend BarEnd As Double
            Friend BarColor As String
            Friend IconSet As String
            Friend IconIndex As Integer
            Friend ShowValue As Boolean = True
        End Class

    End Class

End Namespace
