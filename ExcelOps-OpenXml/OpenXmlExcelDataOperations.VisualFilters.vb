Imports System.Globalization
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Sets worksheet AutoFilter criteria for fill, font color or icons and reapplies row visibility.</summary>
        ''' <param name="range">Filter rectangle including the header.</param>
        ''' <param name="filters">Appearance criteria on distinct fields. An empty list clears the criteria.</param>
        Public Sub SetWorksheetVisualFilters(range As ExcelRange, filters As IReadOnlyList(Of ExcelVisualFilter))
            ValidateFormattingRange(range)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(range.SheetName)
                Dim previous = part.Worksheet.GetFirstChild(Of AutoFilter)()
                ValidateWorksheetFilterRange(range, previous)
                Dim styles As Stylesheet = Nothing
                Dim replacement = CreateVisualAutoFilter(range, filters, previous, styles)
                InstallWorksheetFilter(part, range, previous, replacement, candidateStyles:=styles)
            End Using
        End Sub

        ''' <summary>Sets Excel table AutoFilter criteria for fill, font color or icons and reapplies row visibility.</summary>
        ''' <param name="sheetName">Name of the worksheet containing the table.</param>
        ''' <param name="tableName">Name of the table.</param>
        ''' <param name="filters">Appearance criteria on distinct fields. An empty list clears the criteria.</param>
        Public Sub SetExcelTableVisualFilters(sheetName As String, tableName As String, filters As IReadOnlyList(Of ExcelVisualFilter))
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim tablePart = FindTableForFiltering(part, tableName)
                Dim table = DirectCast(CurrentTable(tablePart).CloneNode(True), Table)
                Dim range = TableFilterRange(sheetName, table)
                Dim previous = table.GetFirstChild(Of AutoFilter)()
                Dim styles As Stylesheet = Nothing
                Dim replacement = CreateVisualAutoFilter(range, filters, previous, styles)
                InstallTableFilter(part, tablePart, table, range, previous, replacement, candidateStyles:=styles)
            End Using
        End Sub

        ''' <summary>Reads stored appearance criteria for a worksheet or Excel table.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="tableName">Table name, or null to inspect the worksheet filter.</param>
        ''' <returns>Supported fill, font color and icon criteria in filter-column order.</returns>
        Public Function GetVisualFilters(sheetName As String, Optional tableName As String = Nothing) As IReadOnlyList(Of ExcelVisualFilter)
            Using LockWorkbookOperation()
                Dim part = GetWorksheetPart(sheetName)
                Dim stored = If(tableName Is Nothing, part.Worksheet.GetFirstChild(Of AutoFilter)(),
                    CurrentTable(FindTableForFiltering(part, tableName)).GetFirstChild(Of AutoFilter)())
                Dim criteria = If(stored?.Elements(Of FilterColumn)(), Enumerable.Empty(Of FilterColumn)()).
                    Where(AddressOf IsVisualFilterColumn).Select(Function(column) ReadVisualFilter(column, CurrentStyles)).ToArray()
                Return Array.AsReadOnly(criteria)
            End Using
        End Function

        Private Function CreateVisualAutoFilter(range As ExcelRange, filters As IReadOnlyList(Of ExcelVisualFilter), previous As AutoFilter,
                                               ByRef styles As Stylesheet) As AutoFilter
            If filters Is Nothing Then Throw New ArgumentNullException(NameOf(filters))
            Dim width = range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex + 1
            Dim usedFields As New HashSet(Of Integer)
            Dim result As New AutoFilter With {.Reference = WorksheetRuleAddress(range)}
            For Each condition In filters.OrderBy(Function(item) If(item?.ColumnIndex, -1))
                If condition Is Nothing OrElse condition.ColumnIndex >= width OrElse Not usedFields.Add(condition.ColumnIndex) Then
                    Throw New ArgumentException("Expected distinct appearance filter fields within the range.", NameOf(filters))
                End If
                Dim stored As OpenXmlElement
                If condition.Criterion = ExcelSortCriterion.Icon Then
                    Dim icon As New IconFilter With {.IconSet = New IconSetValues(If(condition.IconSet, "3Arrows"))}
                    If condition.IconIndex.HasValue Then
                        ValidateClassicFilterIcon(condition.IconSet, condition.IconIndex.Value)
                        icon.IconId = CUInt(condition.IconIndex.Value)
                    End If
                    stored = icon
                Else
                    Dim pattern = If(condition.Color Is Nothing,
                        New PatternFill(New ForegroundColor With {.Indexed = 64UI}, New BackgroundColor With {.Indexed = 65UI}) With {.PatternType = PatternValues.None},
                        New PatternFill(WriteStyleColor(New ForegroundColor(), condition.Color),
                            If(condition.Color Is ExcelStyleColor.Automatic, New BackgroundColor With {.Indexed = 65UI},
                                New BackgroundColor With {.Rgb = "FFFFFFFF"})) With {.PatternType = PatternValues.Solid})
                    If styles Is Nothing Then
                        styles = If(DirectCast(CurrentStyles?.CloneNode(True), Stylesheet), New Stylesheet())
                        InitializeCellFormats(styles)
                        If styles.DifferentialFormats Is Nothing Then styles.DifferentialFormats = New DifferentialFormats()
                    End If
                    Dim differential As New DifferentialFormat With {.Fill = New Fill(pattern)}
                    Dim entries = styles.DifferentialFormats.Elements(Of DifferentialFormat)().ToArray()
                    Dim index = Array.FindIndex(entries, Function(item) item.OuterXml = differential.OuterXml)
                    stored = New ColorFilter With {
                        .FormatId = If(index >= 0, CUInt(index), WorksheetStyleTransfer.AppendStyleRecord(styles.DifferentialFormats, differential)),
                        .CellColor = condition.Criterion = ExcelSortCriterion.CellColor
                    }
                End If
                result.AppendChild(New FilterColumn(stored) With {.ColumnId = CUInt(condition.ColumnIndex)})
            Next
            Dim sort = previous?.GetFirstChild(Of SortState)()
            If sort IsNot Nothing Then result.AppendChild(sort.CloneNode(True))
            Return result
        End Function

        Private Shared Function IsVisualFilterColumn(column As FilterColumn) As Boolean
            Return column.GetFirstChild(Of ColorFilter)() IsNot Nothing OrElse column.GetFirstChild(Of IconFilter)() IsNot Nothing
        End Function

        Private Shared Function ReadVisualFilter(column As FilterColumn, styles As Stylesheet) As ExcelVisualFilter
            If column.ColumnId Is Nothing Then Throw New NotSupportedException("The saved appearance filter has no field.")
            Dim field = CInt(column.ColumnId.Value)
            Dim icon = column.GetFirstChild(Of IconFilter)()
            If icon IsNot Nothing Then
                If icon.IconId Is Nothing Then Return ExcelVisualFilter.NoIcon(field)
                Dim iconSet = icon.IconSet?.InnerText
                ValidateClassicFilterIcon(iconSet, CInt(icon.IconId.Value))
                Return ExcelVisualFilter.Icon(field, iconSet, CInt(icon.IconId.Value))
            End If

            Dim stored = column.GetFirstChild(Of ColorFilter)()
            Dim index = stored.FormatId?.Value
            If Not index.HasValue OrElse index.Value > Integer.MaxValue Then Throw New NotSupportedException("The saved color filter has an invalid style reference.")
            Dim style = styles?.DifferentialFormats?.Elements(Of DifferentialFormat)().ElementAtOrDefault(CInt(index.Value))
            If style Is Nothing Then Throw New NotSupportedException("The saved color filter refers to a missing differential format.")
            Dim isFill = If(stored.CellColor?.Value, True)
            Dim pattern = style.Fill?.PatternFill
            If isFill AndAlso pattern?.PatternType?.Value = PatternValues.None Then Return ExcelVisualFilter.CellColor(field, Nothing)
            Dim color = ReadStyleColor(If(isFill, Nothing, style.Font?.Color))
            color = If(color, If(ReadStyleColor(pattern?.ForegroundColor), ReadStyleColor(pattern?.BackgroundColor)))
            If color Is Nothing OrElse (isFill AndAlso color Is ExcelStyleColor.Automatic) Then
                Throw New NotSupportedException("The saved color filter does not identify a supported color.")
            End If
            Return If(isFill, ExcelVisualFilter.CellColor(field, color), ExcelVisualFilter.FontColor(field, color))
        End Function

        Private Shared Sub ValidateClassicFilterIcon(iconSet As String, index As Integer)
            If iconSet Is Nothing OrElse Not ClassicIconSets.Contains(iconSet) OrElse index >= AscW(iconSet(0)) - AscW("0"c) Then
                Throw New NotSupportedException("Expected a classic AutoFilter icon set and a valid icon index.")
            End If
        End Sub

        Private Function BuildVisualFilterTest(range As ExcelRange, column As FilterColumn, styles As Stylesheet) As Func(Of Integer, Boolean)
            Dim condition = ReadVisualFilter(column, styles)
            Dim field = range.AddressStart.ColumnIndex + condition.ColumnIndex
            Dim palette = GetThemePalette()
            Dim wanted = CssDesignColor(condition.Color, palette)
            Dim rules = ReadConditionalDisplayRules(GetWorksheetPart(range.SheetName).Worksheet, range.SheetName)
            Dim calculation As FormulaCalculation = Nothing
            Dim isFill = condition.Criterion = ExcelSortCriterion.CellColor
            Return Function(row)
                       Dim cell As New ExcelCell(range.SheetName, row, field, ExcelCell.ValueTypes.All)
                       Dim appearance = ResolveConditionalAppearance(rules, cell, Not CalculationModuleDisabled, calculation, palette)
                       If condition.Criterion = ExcelSortCriterion.Icon Then
                           If Not condition.IconIndex.HasValue Then Return appearance.IconSet Is Nothing
                           Return String.Equals(appearance.IconSet, condition.IconSet, StringComparison.Ordinal) AndAlso
                               appearance.IconIndex = condition.IconIndex.Value
                       End If
                       Dim effective = GetCellFormatting(cell)
                       For index = appearance.Styles.Count - 1 To 0 Step -1
                           OverlayRuleStyle(effective, appearance.Styles(index))
                       Next
                       Dim color = If(isFill, effective.FillStyleColor, effective.FontStyleColor)
                       If Not isFill AndAlso Not appearance.Styles.Any(Function(style) style.Font?.Color IsNot Nothing) Then
                           Dim richText = ReadFilterRichText(GetCell(range.SheetName, row, field))
                           If richText IsNot Nothing AndAlso richText.Elements(Of Run)().Any() Then
                               Return richText.Elements(Of Run)().Any(
                                   Function(run) FilterColorMatches(If(ReadStyleColor(run.RunProperties?.GetFirstChild(Of Color)()), color), wanted, condition, palette))
                           End If
                       End If
                       Return FilterColorMatches(color, wanted, condition, palette)
                   End Function
        End Function

        Private Function ReadFilterRichText(cell As Cell) As OpenXmlCompositeElement
            If cell?.DataType?.Value = CellValues.InlineString Then Return cell.InlineString
            Dim index As Integer
            If cell?.DataType?.Value = CellValues.SharedString AndAlso
                Integer.TryParse(cell.CellValue?.Text, NumberStyles.None, CultureInfo.InvariantCulture, index) Then
                Return WorkbookPart.SharedStringTablePart?.SharedStringTable?.Elements(Of SharedStringItem)().ElementAtOrDefault(index)
            End If
            Return Nothing
        End Function

        Private Shared Function FilterColorMatches(actual As ExcelStyleColor, wanted As String, condition As ExcelVisualFilter, palette As String()) As Boolean
            If condition.Color Is Nothing Then Return actual Is Nothing
            If condition.Color Is ExcelStyleColor.Automatic Then Return actual Is Nothing OrElse actual Is ExcelStyleColor.Automatic
            Return wanted IsNot Nothing AndAlso String.Equals(wanted, CssDesignColor(actual, palette), StringComparison.OrdinalIgnoreCase)
        End Function

    End Class

End Namespace
