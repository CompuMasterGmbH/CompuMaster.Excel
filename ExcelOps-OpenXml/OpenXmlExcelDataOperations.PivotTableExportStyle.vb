Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Shared ReadOnly PivotLightHeader As New DifferentialFormat(New Font(New Bold()),
            New Fill(New PatternFill(New BackgroundColor With {.Theme = 4UI, .Tint = 0.7999816888943144})))
        Private Shared ReadOnly PivotLightFilter As New DifferentialFormat(
            New Fill(New PatternFill(New BackgroundColor With {.Theme = 4UI, .Tint = 0.7999816888943144})))
        Private Shared ReadOnly PivotLightSubtotalColumn As New DifferentialFormat(
            New Fill(New PatternFill(New BackgroundColor With {.Theme = 0UI, .Tint = -0.1499984740745262})))
        Private Shared ReadOnly PivotLightBold As New DifferentialFormat(New Font(New Bold()))
        Private Shared ReadOnly PivotLightTop As New DifferentialFormat(New Border(
            New TopBorder(New Color With {.Theme = 4UI, .Tint = 0.3999755851924192}) With {.Style = BorderStyleValues.Thin}))
        Private Shared ReadOnly PivotLightBottom As New DifferentialFormat(New Border(
            New BottomBorder(New Color With {.Theme = 4UI, .Tint = 0.3999755851924192}) With {.Style = BorderStyleValues.Thin}))

        Private Shared Function PivotExportStyles(sheet As WorksheetPart, sheetName As String, styles As Stylesheet) As ExportPivotStyle()
            Dim result As New List(Of ExportPivotStyle)
            Dim customStyles = styles?.TableStyles?.Elements(Of TableStyle)().ToArray()
            Dim formats = styles?.DifferentialFormats?.Elements(Of DifferentialFormat)().ToArray()
            For Each pivot In sheet.PivotTableParts
                Dim definition = pivot.PivotTableDefinition
                Dim location = definition?.Location
                Dim style = definition?.GetFirstChild(Of PivotTableStyle)()
                Dim name = style?.Name?.Value
                If String.IsNullOrEmpty(location?.Reference?.Value) OrElse String.IsNullOrEmpty(name) Then Continue For
                Dim custom = customStyles?.FirstOrDefault(Function(item) String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
                Dim light = String.Equals(name, "PivotStyleLight16", StringComparison.OrdinalIgnoreCase)
                If Not light AndAlso custom Is Nothing Then Continue For
                Dim bounds As New ExcelRange(sheetName, location.Reference.Value)
                Dim first = bounds.AddressStart
                Dim pageRows = If(location.RowPageCount?.Value, 0UI)
                Dim pageColumns = If(location.ColumnsPerPage?.Value, 1UI)
                Dim areas = If(pageRows > 0UI AndAlso first.RowIndex > pageRows, PivotAreas(bounds, pageRows, pageColumns), {bounds})
                result.Add(New ExportPivotStyle With {
                    .Report = bounds, .Filter = areas.ElementAtOrDefault(1), .Light = light AndAlso custom Is Nothing,
                    .FirstDataRow = CInt(If(location.FirstDataRow?.Value, 0UI)), .FirstDataColumn = CInt(If(location.FirstDataColumn?.Value, 0UI)),
                    .Rows = ReadPivotStyleBands(definition.RowItems, If(definition.RowFields?.ChildElements.Count, 0)),
                    .Columns = ReadPivotStyleBands(definition.ColumnItems, If(definition.ColumnFields?.ChildElements.Count, 0)),
                    .Settings = style, .Custom = custom?.Elements(Of TableStyleElement)().ToArray(), .Formats = formats
                })
            Next
            Return result.ToArray()
        End Function

        Private Shared Function ReadPivotStyleBands(items As DocumentFormat.OpenXml.OpenXmlElement, fields As Integer) As String()
            If items Is Nothing Then Return Array.Empty(Of String)()
            Return items.ChildElements.Select(
                Function(item)
                    Dim kind = PivotAttributeValue(item, "t")
                    If kind = "grand" Then Return "total"
                    Dim repeats As Integer
                    Integer.TryParse(PivotAttributeValue(item, "r"), repeats)
                    If kind IsNot Nothing AndAlso kind <> "data" Then Return "subtotal"
                    If repeats + item.ChildElements.Count < fields Then Return "subtotal"
                    Return "data"
                End Function).ToArray()
        End Function

        Private Shared Iterator Function PivotCellStyles(reports As ExportPivotStyle(), row As Integer, column As Integer) As IEnumerable(Of DifferentialFormat)
            For Each report In reports
                Dim inFilter = report.Filter IsNot Nothing AndAlso CellIsInRange(row, column, report.Filter)
                If Not inFilter AndAlso Not CellIsInRange(row, column, report.Report) Then Continue For
                Dim fromRow = row - report.Report.AddressStart.RowIndex
                Dim fromColumn = column - report.Report.AddressStart.ColumnIndex
                Dim rowBand = fromRow - report.FirstDataRow
                Dim colBand = fromColumn - report.FirstDataColumn
                Dim rowKind = PivotStyleBand(report.Rows, rowBand)
                Dim colKind = PivotStyleBand(report.Columns, colBand)
                If report.Light Then
                    If inFilter Then
                        Yield PivotLightFilter
                        Yield PivotLightBottom
                    ElseIf rowBand < 0 Then
                        Yield PivotLightHeader
                        If colKind = "subtotal" AndAlso rowBand < -1 Then Yield PivotLightSubtotalColumn
                        If rowBand = -1 Then Yield PivotLightBottom
                    ElseIf rowKind = "total" Then
                        Yield PivotLightHeader
                        Yield PivotLightTop
                    ElseIf rowKind = "subtotal" Then
                        Yield PivotLightBold
                        Yield PivotLightTop
                        Yield PivotLightBottom
                    Else
                        If PivotStyleBand(report.Rows, rowBand - 1) = "subtotal" Then Yield PivotLightTop
                        If PivotStyleBand(report.Rows, rowBand + 1) = "subtotal" OrElse PivotStyleBand(report.Rows, rowBand + 1) = "total" Then Yield PivotLightBottom
                    End If
                ElseIf report.Formats IsNot Nothing Then
                    Dim roles As New List(Of String) From {"wholeTable"}
                    If inFilter Then
                        roles.Add(If(column = report.Filter.AddressStart.ColumnIndex, "pageFieldLabels", "pageFieldValues"))
                    Else
                        If rowBand < 0 Then
                            roles.Add("headerRow")
                            If fromColumn = 0 Then roles.Add("firstHeaderCell")
                        End If
                        If colBand < 0 Then roles.Add("firstColumn")
                        If colKind = "total" Then roles.Add("lastColumn")
                        If colKind = "subtotal" Then roles.Add("firstSubtotalColumn")
                        If rowKind = "subtotal" Then roles.Add("firstSubtotalRow")
                        If rowKind = "total" Then
                            roles.Add("totalRow")
                            If fromColumn = 0 Then roles.Add("firstTotalCell")
                            If column = report.Report.AddressEnd.ColumnIndex Then roles.Add("lastTotalCell")
                        End If
                        If rowBand >= 0 AndAlso report.Settings.ShowRowStripes?.Value = True Then
                            roles.Insert(1, If(rowBand Mod 2 = 0, "firstRowStripe", "secondRowStripe"))
                        End If
                        If colBand >= 0 AndAlso report.Settings.ShowColumnStripes?.Value = True Then
                            roles.Insert(1, If(colBand Mod 2 = 0, "firstColumnStripe", "secondColumnStripe"))
                        End If
                    End If
                    For Each role In roles
                        Dim element = report.Custom.FirstOrDefault(Function(item) item.Type?.InnerText = role)
                        Dim index = If(element?.FormatId?.Value, UInteger.MaxValue)
                        If index < report.Formats.Length Then Yield report.Formats(CInt(index))
                    Next
                End If
            Next
        End Function

        Private Shared Function PivotStyleBand(bands As String(), index As Integer) As String
            If index < 0 OrElse index >= bands.Length Then Return Nothing
            Return bands(index)
        End Function

        Private NotInheritable Class ExportPivotStyle
            Friend Report As ExcelRange
            Friend Filter As ExcelRange
            Friend Light As Boolean
            Friend FirstDataRow As Integer
            Friend FirstDataColumn As Integer
            Friend Rows As String()
            Friend Columns As String()
            Friend Settings As PivotTableStyle
            Friend Custom As TableStyleElement()
            Friend Formats As DifferentialFormat()
        End Class

    End Class

End Namespace