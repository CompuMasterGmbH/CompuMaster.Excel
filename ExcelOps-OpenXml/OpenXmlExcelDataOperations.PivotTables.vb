Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Lists the stored PivotTables on a worksheet.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <returns>Detached report and cache metadata, including for reports that cannot be refreshed by this engine.</returns>
        Public Function GetPivotTables(sheetName As String) As IReadOnlyList(Of ExcelPivotTableInfo)
            Using LockWorkbookOperation()
                Return Array.AsReadOnly(GetWorksheetPart(sheetName).PivotTableParts.Select(
                    Function(part)
                        Dim definition = part.PivotTableDefinition
                        Dim cache = part.PivotTableCacheDefinitionPart?.PivotCacheDefinition
                        Dim source = cache?.CacheSource?.GetFirstChild(Of WorksheetSource)()
                        Dim fields = If(cache?.CacheFields?.Elements(Of CacheField)().Select(
                            Function(field) DecodeText(field.Name?.Value)).ToArray(), Array.Empty(Of String)())
                        Return New ExcelPivotTableInfo(definition.Name.Value, sheetName, definition.Location?.Reference?.Value,
                            cache?.CacheSource?.Type?.InnerText, source?.Sheet?.Value, source?.Reference?.Value,
                            source?.Name?.Value, fields, If(cache?.RefreshOnLoad?.Value, False))
                    End Function).ToArray())
            End Using
        End Function

        ''' <summary>Creates a classic PivotTable from a local worksheet range and calculates its displayed values.</summary>
        ''' <param name="name">A workbook-unique PivotTable name.</param>
        ''' <param name="source">The rectangle containing the header and at least one data row.</param>
        ''' <param name="target">The upper-left cell of the report.</param>
        ''' <param name="layout">The row field, optional column field and value field to display.</param>
        ''' <param name="calculationMode">Specifies how to handle formula cells with missing results in the source.</param>
        Public Sub AddPivotTable(name As String, source As ExcelRange, target As ExcelCell, layout As ExcelPivotTableLayout,
                                 calculationMode As FormulaCalculationMode)
            ValidateFormattingRange(source)
            Using LockWorkbookOperation()
                CreateWorksheetPivot(name, source, Nothing, target, layout, calculationMode)
            End Using
        End Sub

        ''' <summary>Creates a classic PivotTable from an Excel table in the same workbook.</summary>
        ''' <param name="name">A workbook-unique PivotTable name.</param>
        ''' <param name="sourceTableName">The Excel table supplying headers and data rows.</param>
        ''' <param name="target">The upper-left cell of the report.</param>
        ''' <param name="layout">The row field, optional column field and value field to display.</param>
        ''' <param name="calculationMode">Specifies how to handle formula cells with missing results in the source.</param>
        ''' <remarks>Refreshing the PivotTable uses the current table size.</remarks>
        Public Sub AddPivotTableFromExcelTable(name As String, sourceTableName As String, target As ExcelCell, layout As ExcelPivotTableLayout,
                                               calculationMode As FormulaCalculationMode)
            If String.IsNullOrWhiteSpace(sourceTableName) Then Throw New ArgumentException("Expected an Excel table name.", NameOf(sourceTableName))
            Using LockWorkbookOperation()
                CreateWorksheetPivot(name, ResolvePivotTableSource(sourceTableName), sourceTableName, target, layout, calculationMode)
            End Using
        End Sub

        ''' <summary>Refreshes a supported worksheet PivotTable from its source data.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <param name="name">The PivotTable name.</param>
        ''' <param name="calculationMode">Specifies how to handle formula cells with missing results in the source.</param>
        ''' <remarks>Rebuilds the cache and displayed values for the supported classic layout. Other layouts can request refresh in Excel.</remarks>
        Public Sub RefreshPivotTable(sheetName As String, name As String, calculationMode As FormulaCalculationMode)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim existing = RequireWorksheetPivot(worksheet, name)
                ReplaceWorksheetPivot(worksheet, sheetName, existing, ReadEditablePivotLayout(sheetName, existing), calculationMode)
            End Using
        End Sub

        ''' <summary>Changes the fields and display layout of a supported worksheet PivotTable.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <param name="name">The PivotTable name.</param>
        ''' <param name="layout">The replacement layout.</param>
        ''' <param name="calculationMode">Specifies how to handle formula cells with missing results in the source.</param>
        ''' <remarks>Retains the source and upper-left destination cell, and recalculates the result.</remarks>
        Public Sub SetPivotTableLayout(sheetName As String, name As String, layout As ExcelPivotTableLayout, calculationMode As FormulaCalculationMode)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim existing = RequireWorksheetPivot(worksheet, name)
                ReadEditablePivotLayout(sheetName, existing)
                ReplaceWorksheetPivot(worksheet, sheetName, existing, layout, calculationMode)
            End Using
        End Sub

        ''' <summary>Changes the worksheet source range of a supported PivotTable and recalculates the report.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <param name="name">The PivotTable name.</param>
        ''' <param name="source">The new header and data range in the same workbook.</param>
        ''' <param name="calculationMode">Specifies how to handle formula cells with missing results in the source.</param>
        Public Sub SetPivotTableSourceRange(sheetName As String, name As String, source As ExcelRange, calculationMode As FormulaCalculationMode)
            ValidateFormattingRange(source)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim existing = RequireWorksheetPivot(worksheet, name)
                ReplaceWorksheetPivot(worksheet, sheetName, existing, ReadEditablePivotLayout(sheetName, existing), calculationMode, source)
            End Using
        End Sub

        ''' <summary>Sets whether Excel should refresh the PivotTable cache on workbook open.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <param name="name">The PivotTable name.</param>
        ''' <param name="enabled">Whether to request an Excel refresh.</param>
        ''' <remarks>Applies to all reports that share this cache. External data sources are not modified.</remarks>
        Public Sub SetPivotTableRefreshOnOpen(sheetName As String, name As String, enabled As Boolean)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim existing = RequireWorksheetPivot(worksheet, name)
                If LocalPivotWorksheetSource(existing.PivotTableCacheDefinitionPart?.PivotCacheDefinition) Is Nothing Then
                    Throw UnsupportedOperation("Changing the refresh policy of a PivotTable with a non-worksheet source")
                End If
                Dim sheetId = WorkbookPart.GetIdOfPart(worksheet)
                Dim tableId = worksheet.GetIdOfPart(existing)
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim report = DirectCast(book.GetPartById(sheetId), WorksheetPart)
                            Dim pivot = DirectCast(report.GetPartById(tableId), PivotTablePart)
                            Dim cache = pivot.PivotTableCacheDefinitionPart.PivotCacheDefinition
                            cache.RefreshOnLoad = enabled
                            cache.Save()
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
            End Using
        End Sub

        ''' <summary>Removes a PivotTable and clears its displayed report cells.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <param name="name">The PivotTable name.</param>
        ''' <returns>True when the PivotTable was found and removed.</returns>
        ''' <remarks>Retains the source data. A cache still in use by another report is preserved.</remarks>
        Public Function RemovePivotTable(sheetName As String, name As String) As Boolean
            ValidateEditableDefinedName(name)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim existing = FindWorksheetPivot(worksheet, name)
                If existing Is Nothing Then Return False
                Dim bounds = EditablePivotBounds(sheetName, existing)
                ApplyPivotReport(worksheet, existing, bounds, Nothing)
                Return True
            End Using
        End Function

        Private Sub CreateWorksheetPivot(name As String, source As ExcelRange, sourceName As String, target As ExcelCell,
                                         layout As ExcelPivotTableLayout, mode As FormulaCalculationMode)
            ValidateEditableDefinedName(name)
            ValidateAddress(target)
            ValidateCoordinates(target.RowIndex, target.ColumnIndex)
            If WorkbookPart.WorksheetParts.Any(Function(part) FindWorksheetPivot(part, name) IsNot Nothing) Then
                Throw New ArgumentException("The workbook already has a PivotTable with that name.", NameOf(name))
            End If
            Dim worksheet = GetWorksheetPart(target.SheetName)
            Dim report = BuildPivotReport(name, source, sourceName, target, layout, mode)
            ValidatePivotReportArea(worksheet, report, Nothing)
            ApplyPivotReport(worksheet, Nothing, Nothing, report)
        End Sub

        Private Sub ReplaceWorksheetPivot(worksheet As WorksheetPart, sheetName As String, existing As PivotTablePart,
                                          layout As ExcelPivotTableLayout, mode As FormulaCalculationMode, Optional source As ExcelRange = Nothing)
            Dim oldBounds = EditablePivotBounds(sheetName, existing)
            Dim cache = existing.PivotTableCacheDefinitionPart.PivotCacheDefinition
            Dim input = cache.CacheSource.GetFirstChild(Of WorksheetSource)()
            Dim sourceName = If(source Is Nothing, input.Name?.Value, Nothing)
            Dim range = If(source, If(sourceName Is Nothing, New ExcelRange(input.Sheet.Value, input.Reference.Value),
                                      ResolvePivotTableSource(sourceName)))
            Dim report = BuildPivotReport(existing.PivotTableDefinition.Name.Value, range, sourceName, oldBounds.AddressStart, layout, mode)
            report.RefreshOnOpen = If(cache.RefreshOnLoad?.Value, False)
            ValidatePivotReportArea(worksheet, report, oldBounds, existing)
            ApplyPivotReport(worksheet, existing, oldBounds, report)
        End Sub

        Private Function ResolvePivotTableSource(sourceName As String) As ExcelRange
            For Each sheet In WorkbookSheets()
                Dim worksheet = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                If worksheet Is Nothing Then Continue For
                For Each part In worksheet.TableDefinitionParts
                    Dim table = CurrentTable(part)
                    If Not String.Equals(table.DisplayName?.Value, sourceName, StringComparison.OrdinalIgnoreCase) Then Continue For
                    If If(table.HeaderRowCount?.Value, 1UI) <> 1UI Then Throw UnsupportedOperation("Using a table without a header row as a PivotTable source")
                    Dim range As New ExcelRange(sheet.Name.Value, table.Reference.Value)
                    Dim totals = CInt(If(table.TotalsRowCount?.Value, 0UI))
                    If totals = 0 Then Return range
                    Return New ExcelRange(range.AddressStart, New ExcelCell(sheet.Name.Value, range.AddressEnd.RowIndex - totals,
                        range.AddressEnd.ColumnIndex, ExcelCell.ValueTypes.All))
                Next
            Next
            Throw UnsupportedOperation("Refreshing a PivotTable with a missing Excel table or a defined-name source")
        End Function

        Private Shared Function FindWorksheetPivot(worksheet As WorksheetPart, name As String) As PivotTablePart
            Return worksheet.PivotTableParts.SingleOrDefault(Function(part) String.Equals(part.PivotTableDefinition?.Name?.Value, name,
                StringComparison.OrdinalIgnoreCase))
        End Function

        Private Shared Function RequireWorksheetPivot(worksheet As WorksheetPart, name As String) As PivotTablePart
            ValidateEditableDefinedName(name)
            Dim part = FindWorksheetPivot(worksheet, name)
            If part Is Nothing Then Throw New ArgumentException("The worksheet has no PivotTable with that name.", NameOf(name))
            Return part
        End Function

        Private Shared Function LocalPivotWorksheetSource(cache As PivotCacheDefinition) As WorksheetSource
            If cache?.CacheSource?.Type?.Value <> SourceValues.Worksheet Then Return Nothing
            Dim source = cache?.CacheSource?.GetFirstChild(Of WorksheetSource)()
            If source Is Nothing OrElse source.GetAttributes().Any(
                Function(attribute) attribute.NamespaceUri = PivotRelationshipNamespace.NamespaceName) Then Return Nothing
            Return source
        End Function

        Private Function ReadEditablePivotLayout(sheetName As String, part As PivotTablePart) As ExcelPivotTableLayout
            Dim definition = part.PivotTableDefinition
            Dim cache = part.PivotTableCacheDefinitionPart?.PivotCacheDefinition
            Dim input = LocalPivotWorksheetSource(cache)
            Dim rows = definition.RowFields?.ChildElements.ToArray()
            Dim columns = definition.ColumnFields?.ChildElements.ToArray()
            Dim measures = definition.DataFields?.Elements(Of DataField)().ToArray()
            If input Is Nothing OrElse cache.CacheFields Is Nothing OrElse
                (input.Name Is Nothing AndAlso (input.Sheet Is Nothing OrElse input.Reference Is Nothing)) OrElse
                If(rows?.Length, 0) <> 1 OrElse If(columns?.Length, 0) > 1 OrElse If(measures?.Length, 0) <> 1 OrElse
                definition.PageFields?.HasChildren = True OrElse cache.Descendants(Of FieldGroup)().Any() OrElse
                Not If(definition.RowGrandTotals?.Value, True) OrElse Not If(definition.ColumnGrandTotals?.Value, True) OrElse
                definition.ChildElements.Any(Function(child) {"formats", "conditionalFormats", "chartFormats", "filters"}.Contains(child.LocalName)) OrElse
                definition.Descendants(Of Items)().SelectMany(Function(items) items.ChildElements).
                    Any(Function(item) {"1", "true"}.Contains(PivotAttributeValue(item, "h"))) Then
                Throw UnsupportedOperation("Refreshing a PivotTable outside the supported classic worksheet layout")
            End If

            Dim fields = cache.CacheFields.Elements(Of CacheField)().Select(Function(field) DecodeText(field.Name.Value)).ToArray()
            Dim rowField = PivotStoredField(fields, PivotAttributeValue(rows(0), "x"))
            Dim columnField = If(If(columns?.Length, 0) = 0, Nothing, PivotStoredField(fields, PivotAttributeValue(columns(0), "x")))
            Dim valueField = PivotStoredField(fields, PivotAttributeValue(measures(0), "fld"))
            Dim aggregationToken = If(measures(0).Subtotal?.InnerText, "sum")
            Dim aggregation As ExcelPivotAggregation
            Select Case aggregationToken
                Case "sum" : aggregation = ExcelPivotAggregation.Sum
                Case "count" : aggregation = ExcelPivotAggregation.Count
                Case "countNums" : aggregation = ExcelPivotAggregation.CountNumbers
                Case "average" : aggregation = ExcelPivotAggregation.Average
                Case "min" : aggregation = ExcelPivotAggregation.Minimum
                Case "max" : aggregation = ExcelPivotAggregation.Maximum
                Case Else : Throw UnsupportedOperation("Refreshing a PivotTable with aggregation " & aggregationToken)
            End Select
            Dim showDataAs = PivotAttributeValue(measures(0), "showDataAs")
            If showDataAs IsNot Nothing AndAlso showDataAs <> "normal" Then Throw UnsupportedOperation("Refreshing a PivotTable with a calculated display value")
            Dim bounds = EditablePivotBounds(sheetName, part)
            Dim first = bounds.AddressStart
            Dim headerRow = first.RowIndex + If(columnField Is Nothing, 0, 1)
            Return New ExcelPivotTableLayout(rowField, valueField) With {
                .ColumnField = columnField, .Aggregation = aggregation,
                .ValueCaption = DecodeText(measures(0).Name?.Value),
                .RowCaption = If(DecodeText(definition.RowHeaderCaption?.Value), StoredPivotCaption(sheetName, headerRow, first.ColumnIndex, "Row Labels")),
                .ColumnCaption = If(DecodeText(PivotAttributeValue(definition, "colHeaderCaption")),
                    If(columnField Is Nothing, "Column Labels", StoredPivotCaption(sheetName, first.RowIndex, first.ColumnIndex + 1, "Column Labels"))),
                .TotalCaption = If(DecodeText(PivotAttributeValue(definition, "grandTotalCaption")),
                    StoredPivotCaption(sheetName, bounds.AddressEnd.RowIndex, first.ColumnIndex, "Grand Total")),
                .StyleName = DecodeText(PivotAttributeValue(definition.GetFirstChild(Of PivotTableStyle)(), "name"))
            }
        End Function

        Private Function StoredPivotCaption(sheetName As String, row As Integer, column As Integer, fallback As String) As String
            Return If(TryCast(ReadCellValue(sheetName, row, column, GetCell(sheetName, row, column)), String), fallback)
        End Function

        Private Shared Function PivotStoredField(fields As String(), index As String) As String
            Dim number As Integer
            If Not Integer.TryParse(index, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, number) OrElse
                number >= fields.Length Then Throw New IO.InvalidDataException("A PivotTable points outside the cache field list.")
            Return fields(number)
        End Function

        Private Shared Function PivotAttributeValue(element As DocumentFormat.OpenXml.OpenXmlElement, localName As String) As String
            Return element?.GetAttributes().FirstOrDefault(
                Function(attribute) attribute.LocalName = localName AndAlso attribute.NamespaceUri.Length = 0).Value
        End Function

        Private Function EditablePivotBounds(sheetName As String, existing As PivotTablePart) As ExcelRange
            Dim definition = existing.PivotTableDefinition
            If definition.PageFields?.HasChildren = True Then Throw UnsupportedOperation("Editing a PivotTable with report filters")
            If String.IsNullOrEmpty(definition.Location?.Reference?.Value) Then Throw New IO.InvalidDataException("A PivotTable has no report location.")
            Return New ExcelRange(sheetName, definition.Location.Reference.Value)
        End Function

    End Class

End Namespace