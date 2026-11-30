Imports System.Globalization
Imports System.Text.RegularExpressions
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private NotInheritable Partial Class FormulaCalculation

            Private Shared ReadOnly PrecisionFormatDecorations As New Regex(
                """(?:[^""]|"""")*""|\\.|[_*].|\[[^\]]*\]|[()\s\p{Sc}]",
                RegexOptions.CultureInvariant)
            Private Shared ReadOnly PrecisionNumberFormat As New Regex(
                "\A[#,0?]*[0#?](?<scaleBefore>,*)(?:\.(?<decimal>[#0?]*)(?<scaleAfter>,*))?(?<percent>%*)(?<scientific>E[+-][0#?]+)?\z",
                RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)
            Private ReadOnly _precisionFormats As New Dictionary(Of UInteger, Match())

            Private Function ApplyDisplayedPrecision(value As Object, worksheet As WorksheetSnapshot,
                                                     cell As Cell, columnIndex As Integer) As Object
                If Not _precisionAsDisplayed OrElse Not TypeOf value Is Double Then Return value
                Dim number = DirectCast(value, Double)
                If number = 0.0 Then Return value
                Dim style = WorksheetCellStyleIndex(worksheet.Part.Worksheet, TryCast(cell?.Parent, Row), cell, columnIndex)
                Dim sections As Match() = Nothing
                If Not _precisionFormats.TryGetValue(style, sections) Then
                    sections = PrecisionFormatDecorations.Replace(NumberFormatCode(_owner.CurrentStyles, style), "").
                        Split(";"c).Select(Function(section) PrecisionNumberFormat.Match(section)).ToArray()
                    _precisionFormats.Add(style, sections)
                End If
                Dim format = sections(If(number < 0.0 AndAlso sections.Length > 1, 1, 0))
                If Not format.Success Then Return value

                Dim places = format.Groups("decimal").Length + 2 * format.Groups("percent").Length -
                    3 * (format.Groups("scaleBefore").Length + format.Groups("scaleAfter").Length)
                If format.Groups("scientific").Success Then places -= CInt(Math.Floor(Math.Log10(Math.Abs(number))))
                If places > 15 OrElse places < -308 Then Return value

                If places < 0 Then Return RoundAt(number, places, "ROUND")
                Dim scale = Math.Pow(10.0, places)
                Dim scaled = number * scale
                If Double.IsInfinity(scaled) Then Return value
                ' Normalize the scaled midpoint and keep the rounded decimal in its nearest Double representation.
                Dim normalized = Double.Parse(scaled.ToString("G15", CultureInfo.InvariantCulture), CultureInfo.InvariantCulture)
                Return Math.Round(normalized, MidpointRounding.AwayFromZero) / scale
            End Function

        End Class

    End Class

End Namespace
