Imports System.Globalization
Imports Color = System.Drawing.Color
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared Function ReadStyleColor(storedColor As ColorType) As ExcelStyleColor
            If storedColor Is Nothing Then Return Nothing
            Dim tint = If(storedColor.Tint?.Value, 0.0)
            If storedColor.Rgb IsNot Nothing Then
                Dim argb As UInteger
                If Not UInteger.TryParse(storedColor.Rgb.Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, argb) Then
                    Throw New IO.InvalidDataException("A workbook style contains an invalid RGB value.")
                End If
                Return New ExcelStyleColor(Color.FromArgb(CInt(argb And &HFFFFFFUI) Or &HFF000000), tint)
            End If
            If storedColor.Theme IsNot Nothing Then Return New ExcelStyleColor(CType(storedColor.Theme.Value, ExcelThemeColorSlot), tint)
            If storedColor.Indexed IsNot Nothing Then Return ExcelStyleColor.FromIndex(CInt(storedColor.Indexed.Value), tint)
            Return ExcelStyleColor.Automatic
        End Function

        Private Shared Function WriteStyleColor(Of T As ColorType)(target As T, color As ExcelStyleColor) As T
            If color Is Nothing OrElse Object.ReferenceEquals(color, ExcelStyleColor.Automatic) Then
                target.Auto = True
                Return target
            End If
            If color.Rgb.HasValue Then target.Rgb = ToSpreadsheetRgb(color.Rgb.Value)
            If color.Theme.HasValue Then target.Theme = CUInt(color.Theme.Value)
            If color.Index.HasValue Then target.Indexed = CUInt(color.Index.Value)
            If color.Tint <> 0 Then target.Tint = color.Tint
            Return target
        End Function

    End Class

End Namespace
