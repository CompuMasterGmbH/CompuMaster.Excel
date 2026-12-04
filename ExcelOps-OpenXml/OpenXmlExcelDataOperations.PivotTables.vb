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
                            source?.Name?.Value, fields, If(cache?.RefreshOnLoad?.Value, False),
                            cache?.CacheSource?.ConnectionId?.Value, PivotSourceConnection(cache)?.Name?.Value)
                    End Function).ToArray())
            End Using
        End Function

        ''' <summary>Reads the editable layout of a worksheet PivotTable.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <param name="name">The PivotTable name.</param>
        ''' <returns>A detached layout containing the fields, filters and display settings that the engine can edit.</returns>
        ''' <exception cref="NotSupportedException">The report uses a source or setting outside the editable layout.</exception>
        Public Function GetPivotTableLayout(sheetName As String, name As String) As ExcelPivotTableLayout
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim pivot = RequireWorksheetPivot(worksheet, name)
                Return ReadEditablePivotLayout(sheetName, pivot, allowExternalData:=IsClassicExternalPivotSource(pivot.PivotTableCacheDefinitionPart?.PivotCacheDefinition))
            End Using
        End Function

        ''' <summary>Creates a classic PivotTable from a local worksheet range and calculates its displayed values.</summary>
        ''' <param name="name">A workbook-unique PivotTable name.</param>
        ''' <param name="source">The rectangle containing the header and at least one data row.</param>
        ''' <param name="target">The upper-left cell of the report.</param>
        ''' <param name="layout">The ordered row, column and value fields and report filters.</param>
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
        ''' <param name="layout">The ordered row, column and value fields and report filters.</param>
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
        ''' <remarks>Rebuilds the cache and displayed values for every report that shares the cache.
        ''' A linked source workbook must already be open and attached to the same <see cref="OpenXmlWorkbookSession"/>.
        ''' The workbook is left unchanged if one of those reports cannot be updated.</remarks>
        Public Sub RefreshPivotTable(sheetName As String, name As String, calculationMode As FormulaCalculationMode)
            WorkbookApplicationCallback.ThrowIfActive()
            SyncLock WorkbookSessionLock
                WithLockedWorkbooks(If(WorkbookSession?.Snapshot(), {Me}),
                    Function()
                        Dim worksheet = GetWorksheetPart(sheetName)
                        Dim existing = RequireWorksheetPivot(worksheet, name)
                        Dim sourceWorkbook = OpenPivotSourceWorkbook(existing.PivotTableCacheDefinitionPart)
                        RefreshSharedWorksheetPivot(existing, calculationMode, sourceWorkbook:=sourceWorkbook)
                        Return True
                    End Function)
            End SyncLock
        End Sub

        Private Function OpenPivotSourceWorkbook(cache As PivotTableCacheDefinitionPart) As OpenXmlExcelDataOperations
            Dim source = PivotWorksheetSource(cache?.PivotCacheDefinition)
            If source?.Id Is Nothing Then Return Nothing
            Dim link = cache.ExternalRelationships.SingleOrDefault(
                Function(item) item.Id = source.Id.Value AndAlso item.RelationshipType = PivotRelationshipNamespace.NamespaceName & "/externalLinkPath")
            If link Is Nothing Then Throw New IO.InvalidDataException("A linked PivotTable source has no workbook relationship.")
            Dim sourceUri = link.Uri
            If Not sourceUri.IsAbsoluteUri Then
                If String.IsNullOrEmpty(WorkbookFilePath) Then Throw UnsupportedOperation("Resolving a relative PivotTable source from an unsaved workbook")
                sourceUri = New Uri(WorkbookFileUri(WorkbookFilePath), sourceUri)
            End If
            If Not sourceUri.IsFile Then Throw UnsupportedOperation("Refreshing a PivotTable from a non-file external source")
            Dim candidates = If(WorkbookSession?.Snapshot(), Array.Empty(Of OpenXmlExcelDataOperations)()).
                Where(Function(item) item IsNot Me AndAlso Not item.IsClosed AndAlso item.MatchesTransferPath(sourceUri)).ToArray()
            If candidates.Length <> 1 Then Throw New InvalidOperationException(
                "Attach exactly one open copy of the linked PivotTable source workbook to the same Open XML workbook session before refreshing it.")
            Return candidates(0)
        End Function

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
                If LinkedPivotControls(existing.PivotTableCacheDefinitionPart).Any() OrElse
                    PivotChartParts(WorkbookPart).Any(Function(chart) SamePivotChartSource(LocalPivotChartSource(chart), sheetName, name)) Then
                    Throw UnsupportedOperation("Removing a PivotTable bound to a PivotChart, slicer or timeline")
                End If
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
            If LinkedPivotControls(existing.PivotTableCacheDefinitionPart).Length > 0 Then
                Throw UnsupportedOperation("Changing the layout or source of a PivotTable bound to slicers or timelines")
            End If
            ApplyPivotChanges({PrepareWorksheetPivot(worksheet, sheetName, existing, layout, mode, source)})
        End Sub

        Private Function PrepareWorksheetPivot(worksheet As WorksheetPart, sheetName As String, existing As PivotTablePart,
                                               layout As ExcelPivotTableLayout, mode As FormulaCalculationMode,
                                               Optional source As ExcelRange = Nothing,
                                               Optional sourceWorkbook As OpenXmlExcelDataOperations = Nothing) As PivotChange
            Dim oldBounds = EditablePivotBounds(sheetName, existing)
            Dim cache = existing.PivotTableCacheDefinitionPart.PivotCacheDefinition
            Dim input = cache.CacheSource.GetFirstChild(Of WorksheetSource)()
            Dim sourceName = If(source Is Nothing, input.Name?.Value, Nothing)
            Dim sourceOwner = If(sourceWorkbook, Me)
            Dim range = If(source, If(sourceName Is Nothing, New ExcelRange(input.Sheet.Value, input.Reference.Value),
                                      sourceOwner.ResolvePivotTableSource(sourceName)))
            Dim report = BuildPivotReport(existing.PivotTableDefinition.Name.Value, range, sourceName, oldBounds.AddressStart, layout, mode, sourceOwner)
            If sourceWorkbook IsNot Nothing Then report.SourceLink = sourceWorkbook.TransferWorkbookPath(allowUnsaved:=False)
            Return PreparePivotChange(worksheet, existing, oldBounds, cache, report)
        End Function

        Private Function PreparePivotChange(worksheet As WorksheetPart, existing As PivotTablePart, oldBounds As ExcelRange,
                                            cache As PivotCacheDefinition, report As PivotReport) As PivotChange
            report.RefreshOnOpen = If(cache.RefreshOnLoad?.Value, False)
            Dim fields = cache.CacheFields.Elements(Of CacheField)().Select(Function(field) DecodeText(field.Name.Value)).ToArray()
            For Each stored In existing.PivotTableDefinition.DataFields.Elements(Of DataField)()
                Dim numberFormat = stored.NumberFormatId?.Value
                If Not numberFormat.HasValue OrElse numberFormat.Value < 164UI Then Continue For
                Dim caption = DecodeText(stored.Name?.Value)
                Dim fieldName = fields(PivotStoredFieldIndex(fields, PivotAttributeValue(stored, "fld")))
                Dim measure = report.Measures.SingleOrDefault(Function(item) String.Equals(item.Caption, caption, StringComparison.OrdinalIgnoreCase) AndAlso
                    String.Equals(report.Fields(item.Field), fieldName, StringComparison.OrdinalIgnoreCase))
                If measure IsNot Nothing Then measure.CustomNumberFormatId = numberFormat
            Next
            ValidatePivotReportArea(worksheet, report, oldBounds, existing)
            Return New PivotChange(worksheet, existing, oldBounds, report)
        End Function

        Private Sub RefreshSharedWorksheetPivot(existing As PivotTablePart, mode As FormulaCalculationMode,
                                                 Optional revisedControl As PivotControl = Nothing, Optional selection As Object() = Nothing,
                                                 Optional dateSelection As ExcelPivotDateFilter = Nothing,
                                                 Optional prepareCharts As Action(Of WorkbookPart) = Nothing,
                                                 Optional sourceWorkbook As OpenXmlExcelDataOperations = Nothing,
                                                 Optional externalData As ExternalPivotValues = Nothing)
            Dim cache = existing.PivotTableCacheDefinitionPart
            If cache Is Nothing Then Throw New IO.InvalidDataException("A PivotTable has no cache.")
            Dim controls = LinkedPivotControls(cache)
            Dim changes As New List(Of PivotChange)
            For Each reference In WorkbookSheets()
                Dim worksheet = TryCast(WorkbookPart.GetPartById(reference.Id.Value), WorksheetPart)
                If worksheet Is Nothing Then Continue For
                Dim name = reference.Name.Value
                For Each part In worksheet.PivotTableParts
                    If part.PivotTableCacheDefinitionPart?.Uri <> cache.Uri Then Continue For
                    Dim layout = ReadEditablePivotLayout(name, part, allowLinkedWorkbook:=sourceWorkbook IsNot Nothing,
                        allowExternalData:=externalData IsNot Nothing)
                    If revisedControl IsNot Nothing AndAlso revisedControl.Matches(reference.SheetId.Value, part.PivotTableDefinition.Name.Value) Then
                        ApplyPivotControlSelection(layout, revisedControl, selection, dateSelection)
                    End If
                    changes.Add(If(externalData Is Nothing, PrepareWorksheetPivot(worksheet, name, part, layout, mode, sourceWorkbook:=sourceWorkbook),
                        PrepareExternalPivot(worksheet, name, part, layout, externalData)))
                Next
            Next
            Dim extensions = If(controls.Length = 0 AndAlso externalData Is Nothing, Nothing,
                cache.PivotCacheDefinition.ChildElements.FirstOrDefault(Function(child) child.LocalName = "extLst"))
            If changes.Count = 1 Then
                Dim singleCacheAxes = If(controls.Length = 0, Nothing, changes(0).Report.Axes)
                ApplyPivotChanges(changes, singleCacheAxes, controls, extensions, prepareCharts)
                Return
            End If
            If changes.Count = 0 Then Throw New IO.InvalidDataException("A PivotTable cache is not attached to any report.")
            For index = 0 To changes.Count - 1
                Dim first = changes(index)
                Dim firstAreas = PivotAreas(first.Report.Bounds, CUInt(first.Report.Filters.Length), 1UI)
                For otherIndex = index + 1 To changes.Count - 1
                    Dim second = changes(otherIndex)
                    If second.Worksheet IsNot first.Worksheet Then Continue For
                    Dim secondAreas = PivotAreas(second.Report.Bounds, CUInt(second.Report.Filters.Length), 1UI)
                    If firstAreas.Any(Function(area) secondAreas.Any(Function(other) IntersectsRange(area, other))) Then
                        Throw New ArgumentException("Refreshing the shared cache would cause PivotTables to overlap.")
                    End If
                Next
            Next
            Dim reports = changes.Select(Function(change) change.Report).ToArray()
            Dim calculatedAxis = If(reports(0).CalculatedItems.FirstOrDefault()?.Field, -1)
            Dim axes As New Dictionary(Of Integer, PivotAxis)
            For Each field In reports.SelectMany(Function(report) report.Axes.Keys).Distinct().ToArray()
                Dim index = field
                Dim related = reports.Where(Function(report) report.Axes.ContainsKey(index)).ToArray()
                If field = calculatedAxis OrElse reports(0).DateGroups.Fields.ContainsKey(field) OrElse reports(0).ItemGroups.HasField(field) OrElse reports(0).NumberGroups.ContainsKey(field) Then
                    axes.Add(field, related(0).Axes(field))
                    Continue For
                End If
                Dim selected = related.SelectMany(Function(report) report.Filters.Concat(report.VisibleItems.Values).
                    Where(Function(filter) filter.Field = index).
                    SelectMany(Function(filter) filter.Selection.Select(Function(item) report.Axes(index).Items(item)))).ToArray()
                Dim axis As New PivotAxis(reports(0).Values, field, LoadOptions.FormulaEvaluationCulture.CompareInfo, selected)
                axes.Add(field, axis)
                For Each report In related
                    Dim previous = report.Axes(field)
                    For Each filter In report.Filters.Concat(report.VisibleItems.Values).Where(Function(item) item.Field = index)
                        filter.Selection = New HashSet(Of Integer)(filter.Selection.Select(Function(item) axis.IndexOf(previous.Items(item))))
                    Next
                    report.Axes(field) = If(report.DescendingFields.Contains(field),
                        New PivotAxis(report.Values, field, LoadOptions.FormulaEvaluationCulture.CompareInfo, selected, descending:=True), axis)
                Next
            Next
            ApplyPivotChanges(changes, axes, controls, extensions, prepareCharts)
        End Sub

        Private Function ResolvePivotTableSource(sourceName As String) As ExcelRange
            For Each sheet In WorkbookSheets()
                Dim worksheet = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                If worksheet Is Nothing Then Continue For
                For Each part In worksheet.TableDefinitionParts
                    Dim table = CurrentTable(part)
                    If Not String.Equals(table.DisplayName?.Value, sourceName, StringComparison.OrdinalIgnoreCase) Then Continue For
                    If If(table.HeaderRowCount?.Value, 1UI) > 1UI Then Throw UnsupportedOperation("Using a table with multiple header rows as a PivotTable source")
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

        Private Shared Function PivotWorksheetSource(cache As PivotCacheDefinition) As WorksheetSource
            If cache?.CacheSource?.Type?.Value <> SourceValues.Worksheet Then Return Nothing
            Return cache.CacheSource.GetFirstChild(Of WorksheetSource)()
        End Function

        Private Shared Function LocalPivotWorksheetSource(cache As PivotCacheDefinition) As WorksheetSource
            Dim source = PivotWorksheetSource(cache)
            If source Is Nothing OrElse source.GetAttributes().Any(
                Function(attribute) attribute.NamespaceUri = PivotRelationshipNamespace.NamespaceName) Then Return Nothing
            Return source
        End Function

        Private Function ReadEditablePivotLayout(sheetName As String, part As PivotTablePart,
                                                 Optional allowLinkedWorkbook As Boolean = False,
                                                 Optional allowExternalData As Boolean = False) As ExcelPivotTableLayout
            Dim definition = part.PivotTableDefinition
            Dim cache = part.PivotTableCacheDefinitionPart?.PivotCacheDefinition
            Dim input = If(allowLinkedWorkbook, PivotWorksheetSource(cache), LocalPivotWorksheetSource(cache))
            Dim rows = definition.RowFields?.ChildElements.Select(Function(item) PivotAttributeValue(item, "x")).ToArray()
            Dim columns = definition.ColumnFields?.ChildElements.Select(Function(item) PivotAttributeValue(item, "x")).ToArray()
            Dim measures = definition.DataFields?.Elements(Of DataField)().ToArray()
            If cache?.CacheFields Is Nothing OrElse
                (Not allowExternalData AndAlso (input Is Nothing OrElse (input.Name Is Nothing AndAlso (input.Sheet Is Nothing OrElse input.Reference Is Nothing)))) OrElse
                If(rows?.Length, 0) = 0 OrElse rows.Contains("-2") OrElse If(measures?.Length, 0) = 0 OrElse
                definition.ChildElements.Any(Function(child) {"formats", "conditionalFormats"}.Contains(child.LocalName)) Then
                Throw UnsupportedOperation("Refreshing a PivotTable outside the supported classic worksheet layout")
            End If

            Dim cacheFields = cache.CacheFields.Elements(Of CacheField)().ToArray()
            Dim pivotFields = definition.PivotFields?.Elements(Of PivotField)().ToArray()
            If pivotFields Is Nothing OrElse pivotFields.Length <> cacheFields.Length Then Throw New IO.InvalidDataException("A PivotTable has inconsistent field lists.")
            Dim fields = cacheFields.Select(Function(field) DecodeText(field.Name.Value)).ToArray()
            Dim dateGroups = ReadPivotDateGroups(cacheFields, fields)
            Dim itemGroups = ReadPivotItemGroups(cacheFields, fields)
            Dim numberGroups = ReadPivotNumberGroups(cacheFields, fields)
            Dim columnIndexes = If(columns, Array.Empty(Of String)()).Where(Function(item) item <> "-2").Select(
                Function(item) PivotStoredFieldIndex(fields, item)).ToArray()
            Dim rowIndexes = rows.Select(Function(item) PivotStoredFieldIndex(fields, item)).ToArray()
            Dim values = measures.Select(
                Function(item)
                    Dim value As New ExcelPivotValueField(fields(PivotStoredFieldIndex(fields, PivotAttributeValue(item, "fld"))),
                        ReadPivotAggregation(item.Subtotal?.InnerText), DecodeText(item.Name?.Value))
                    Select Case PivotAttributeValue(item, "showDataAs")
                        Case Nothing, "normal"
                        Case "percentOfTotal" : value.Display = ExcelPivotValueDisplay.PercentOfGrandTotal
                        Case "percentOfRow" : value.Display = ExcelPivotValueDisplay.PercentOfRowTotal
                        Case "percentOfCol" : value.Display = ExcelPivotValueDisplay.PercentOfColumnTotal
                        Case "runTotal"
                            value.Display = ExcelPivotValueDisplay.RunningTotal
                            value.BaseField = fields(PivotStoredFieldIndex(fields, PivotAttributeValue(item, "baseField")))
                        Case "difference"
                            If PivotAttributeValue(item, "baseItem") <> "1048828" Then
                                Throw UnsupportedOperation("Refreshing a PivotTable difference based on an item other than the previous one")
                            End If
                            value.Display = ExcelPivotValueDisplay.DifferenceFromPrevious
                            value.BaseField = fields(PivotStoredFieldIndex(fields, PivotAttributeValue(item, "baseField")))
                        Case Else : Throw UnsupportedOperation("Refreshing a PivotTable with this calculated display value")
                    End Select
                    Return value
                End Function).ToArray()
            Dim filters As New List(Of ExcelPivotReportFilter)
            If definition.PageFields IsNot Nothing Then
                For Each entry In definition.PageFields.ChildElements
                    Dim index = PivotStoredFieldIndex(fields, PivotAttributeValue(entry, "fld"))
                    Dim fieldItems = pivotFields(index).GetFirstChild(Of Items)()?.ChildElements.ToArray()
                    If fieldItems Is Nothing Then Throw New IO.InvalidDataException("A PivotTable report filter has no field items.")
                    Dim sharedItems = PivotFilterItems(cacheFields(index))
                    Dim raw = PivotAttributeValue(entry, "item")
                    Dim selected As IEnumerable(Of DocumentFormat.OpenXml.OpenXmlElement) = Array.Empty(Of DocumentFormat.OpenXml.OpenXmlElement)()
                    If raw IsNot Nothing Then
                        Dim selection As Integer
                        If Not Integer.TryParse(raw, selection) OrElse selection < 0 OrElse selection >= fieldItems.Length Then
                            Throw New IO.InvalidDataException("A PivotTable report selection points outside the field items.")
                        End If
                        selected = {fieldItems(selection)}
                    ElseIf PivotTrue(pivotFields(index), "multipleItemSelectionAllowed") Then
                        selected = fieldItems.Where(Function(item) PivotAttributeValue(item, "x") IsNot Nothing AndAlso Not PivotTrue(item, "h"))
                    End If
                    filters.Add(New ExcelPivotReportFilter(fields(index), selected.Select(
                        Function(item) ReadPivotCacheItem(sharedItems, PivotAttributeValue(item, "x")))))
                Next
            End If
            Dim visibleItems As New List(Of ExcelPivotReportFilter)
            Dim descending As New List(Of String)
            For Each index In rowIndexes.Concat(columnIndexes)
                Dim field = pivotFields(index)
                If PivotAttributeValue(field, "sortType") = "descending" Then descending.Add(fields(index))
                Dim fieldItems = field.GetFirstChild(Of Items)()?.ChildElements.ToArray()
                If fieldItems Is Nothing OrElse Not fieldItems.Any(Function(item) PivotTrue(item, "h")) Then Continue For
                Dim sharedItems = PivotFilterItems(cacheFields(index))
                visibleItems.Add(New ExcelPivotReportFilter(fields(index), fieldItems.Where(
                    Function(item) PivotAttributeValue(item, "x") IsNot Nothing AndAlso Not PivotTrue(item, "h")).Select(
                    Function(item) ReadPivotCacheItem(sharedItems, PivotAttributeValue(item, "x")))))
            Next
            Dim valueFilters = ReadPivotValueFilters(definition, fields, values)
            Dim dateFilters = ReadPivotDateFilters(definition, fields)
            Dim bounds = EditablePivotBounds(sheetName, part)
            Dim first = bounds.AddressStart
            Dim headerRow = first.RowIndex + CInt(If(definition.Location.FirstDataRow?.Value, 1UI)) - 1
            Dim showBottom = If(definition.ColumnGrandTotals?.Value, True)
            Return New ExcelPivotTableLayout(rowIndexes.Select(Function(index) fields(index)), values) With {
                .ColumnFields = columnIndexes.Select(Function(index) fields(index)).ToArray(), .ReportFilters = filters,
                .AxisFilters = visibleItems, .DescendingFields = descending, .ValueFilters = valueFilters, .DateGroups = dateGroups,
                .DateFilters = dateFilters, .ItemGroups = itemGroups, .NumberGroups = numberGroups, .CalculatedItems = ReadPivotCalculatedItems(cache, cacheFields),
                .CalculatedFields = cacheFields.Where(Function(field) field.Formula IsNot Nothing).
                    Select(Function(field) New ExcelPivotCalculatedField(DecodeText(field.Name.Value), field.Formula.Value)).ToArray(),
                .ShowRowSubtotals = ReadPivotSubtotals(pivotFields, rowIndexes),
                .ShowColumnSubtotals = ReadPivotSubtotals(pivotFields, columnIndexes),
                .ShowGrandTotalRow = showBottom, .ShowGrandTotalColumns = If(definition.RowGrandTotals?.Value, True),
                .RowLayout = ReadPivotRowLayout(definition),
                .RowCaption = If(DecodePivotOptionalText(definition.RowHeaderCaption?.Value), StoredPivotCaption(sheetName, headerRow, first.ColumnIndex, "Row Labels")),
                .ColumnCaption = If(DecodePivotOptionalText(PivotAttributeValue(definition, "colHeaderCaption")),
                    If(columnIndexes.Length = 0, "Column Labels", StoredPivotCaption(sheetName, first.RowIndex,
                        first.ColumnIndex + CInt(If(definition.Location.FirstDataColumn?.Value, 1UI)), "Column Labels"))),
                .TotalCaption = If(DecodePivotOptionalText(PivotAttributeValue(definition, "grandTotalCaption")),
                    If(showBottom, StoredPivotCaption(sheetName, bounds.AddressEnd.RowIndex, first.ColumnIndex, "Grand Total"), "Grand Total")),
                .StyleName = DecodePivotOptionalText(PivotAttributeValue(definition.GetFirstChild(Of PivotTableStyle)(), "name"))
            }
        End Function

        Private Shared Function ReadPivotRowLayout(definition As PivotTableDefinition) As ExcelPivotRowLayout
            If PivotTrue(definition, "outline") Then Return ExcelPivotRowLayout.Outline
            Dim compact = PivotAttributeValue(definition, "compact")
            If compact = "0" OrElse compact = "false" OrElse If(definition.Location.FirstDataColumn?.Value, 1UI) > 1UI Then
                Return ExcelPivotRowLayout.Tabular
            End If
            Return ExcelPivotRowLayout.Compact
        End Function

        Private Function ReadPivotValueFilters(definition As PivotTableDefinition, fields As String(),
                                               values As ExcelPivotValueField()) As IReadOnlyList(Of ExcelPivotValueFilter)
            Dim filters = definition.ChildElements.FirstOrDefault(Function(item) item.LocalName = "filters")
            If filters Is Nothing Then Return Array.Empty(Of ExcelPivotValueFilter)()
            Dim result As New List(Of ExcelPivotValueFilter)
            For Each filter In filters.ChildElements
                Dim type = PivotAttributeValue(filter, "type")
                If type = "dateBetween" Then Continue For
                If type Is Nothing OrElse (type <> "count" AndAlso type <> "percent" AndAlso type <> "sum" AndAlso
                    Not type.StartsWith("value", StringComparison.Ordinal)) Then
                    Throw UnsupportedOperation("Refreshing a PivotTable with this value filter")
                End If
                Dim column = filter.GetFirstChild(Of AutoFilter)()?.GetFirstChild(Of FilterColumn)()
                Dim field = fields(PivotStoredFieldIndex(fields, PivotAttributeValue(filter, "fld")))
                Dim index As Integer
                If Not Integer.TryParse(PivotAttributeValue(filter, "iMeasureFld"), index) OrElse index < 0 OrElse index >= values.Length Then
                    Throw New IO.InvalidDataException("A PivotTable filter points outside the value fields.")
                End If
                Dim caption = values(index).Caption
                If type.StartsWith("value", StringComparison.Ordinal) Then
                    result.Add(ReadPivotValueComparison(field, caption, type, column?.GetFirstChild(Of CustomFilters)()))
                Else
                    result.Add(ReadPivotRankingFilter(field, caption, type, column?.GetFirstChild(Of Top10)()))
                End If
            Next
            Return result
        End Function

        Private Function ReadPivotRankingFilter(field As String, caption As String, type As String, selection As Top10) As ExcelPivotValueFilter
            Dim threshold As Double
            Dim percent = type = "percent"
            If selection Is Nothing OrElse PivotTrue(selection, "percent") <> percent OrElse
                Not Double.TryParse(PivotAttributeValue(selection, "val"), Globalization.NumberStyles.Float,
                    Globalization.CultureInfo.InvariantCulture, threshold) OrElse Double.IsNaN(threshold) OrElse
                Double.IsInfinity(threshold) OrElse threshold < 0 OrElse (percent AndAlso threshold > 100) Then
                Throw UnsupportedOperation("Refreshing a PivotTable with this value ranking filter")
            End If
            Dim top = PivotAttributeValue(selection, "top")
            Dim takeLowest = top = "0" OrElse top = "false"
            If type <> "count" Then
                Return New ExcelPivotValueFilter(field, caption, If(percent, ExcelPivotRanking.Percent, ExcelPivotRanking.Sum), threshold, takeLowest)
            End If
            If threshold < 1 OrElse threshold > Integer.MaxValue OrElse threshold <> System.Math.Truncate(threshold) Then
                Throw UnsupportedOperation("Refreshing a PivotTable with this value ranking filter")
            End If
            Return New ExcelPivotValueFilter(field, caption, CInt(threshold), takeLowest)
        End Function

        Private Function ReadPivotValueComparison(field As String, caption As String, type As String,
                                                  selections As CustomFilters) As ExcelPivotValueFilter
            Dim comparison As ExcelRuleOperator
            If Not [Enum].TryParse(type.Substring("value".Length), comparison) OrElse Not [Enum].IsDefined(GetType(ExcelRuleOperator), comparison) OrElse
                type <> "value" & comparison.ToString() OrElse selections Is Nothing Then
                Throw UnsupportedOperation("Refreshing a PivotTable with this value comparison filter")
            End If
            Dim operators = PivotValueComparisonOperators(comparison)
            If selections.ChildElements.Count <> operators.Length OrElse
                (operators.Length = 2 AndAlso PivotTrue(selections, "and") <> (comparison = ExcelRuleOperator.Between)) Then
                Throw UnsupportedOperation("Refreshing a PivotTable with this value comparison filter")
            End If
            Dim thresholds = operators.Select(
                Function(comparisonOperator)
                    Dim condition = selections.Elements(Of CustomFilter)().FirstOrDefault(
                        Function(item) If(PivotAttributeValue(item, "operator"), "equal") = comparisonOperator)
                    Dim threshold As Double
                    If condition Is Nothing OrElse
                        Not Double.TryParse(PivotAttributeValue(condition, "val"), Globalization.NumberStyles.Float,
                            Globalization.CultureInfo.InvariantCulture, threshold) Then
                        Throw UnsupportedOperation("Refreshing a PivotTable with this value comparison filter")
                    End If
                    Return threshold
                End Function).ToArray()
            Return New ExcelPivotValueFilter(field, caption, comparison, thresholds(0),
                If(thresholds.Length = 2, CType(thresholds(1), Double?), Nothing))
        End Function

        Private Function ReadPivotDateFilters(definition As PivotTableDefinition, fields As String()) As IReadOnlyList(Of ExcelPivotDateFilter)
            Dim filters = definition.ChildElements.FirstOrDefault(Function(item) item.LocalName = "filters")
            If filters Is Nothing Then Return Array.Empty(Of ExcelPivotDateFilter)()
            Dim result As New List(Of ExcelPivotDateFilter)
            Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
            For Each filter In filters.ChildElements.Where(Function(item) PivotAttributeValue(item, "type") = "dateBetween")
                Dim selections = filter.GetFirstChild(Of AutoFilter)()?.GetFirstChild(Of FilterColumn)()?.GetFirstChild(Of CustomFilters)()
                Dim low = selections?.ChildElements.FirstOrDefault(Function(item) PivotAttributeValue(item, "operator") = "greaterThanOrEqual")
                Dim high = selections?.ChildElements.FirstOrDefault(Function(item) PivotAttributeValue(item, "operator") = "lessThanOrEqual")
                If selections Is Nothing OrElse selections.ChildElements.Count <> 2 OrElse low Is Nothing OrElse high Is Nothing OrElse
                    Not PivotTrue(selections, "and") Then Throw UnsupportedOperation("Refreshing a PivotTable with this date interval filter")
                Dim field = fields(PivotStoredFieldIndex(fields, PivotAttributeValue(filter, "fld")))
                result.Add(New ExcelPivotDateFilter(field, PivotDateFromSerial(Xml.XmlConvert.ToDouble(PivotAttributeValue(low, "val")), date1904),
                    PivotDateFromSerial(Xml.XmlConvert.ToDouble(PivotAttributeValue(high, "val")), date1904)))
            Next
            Return result
        End Function

        Private Function ReadPivotSubtotals(fields As PivotField(), indexes As Integer()) As Boolean
            Dim settings = indexes.Take(System.Math.Max(0, indexes.Length - 1)).
                Select(Function(index) If(PivotAttributeValue(fields(index), "defaultSubtotal") Is Nothing, True,
                    PivotTrue(fields(index), "defaultSubtotal"))).Distinct().ToArray()
            If settings.Length > 1 Then Throw UnsupportedOperation("Refreshing a PivotTable with mixed subtotal settings")
            Return settings.Length = 0 OrElse settings(0)
        End Function

        Private Function ReadPivotAggregation(token As String) As ExcelPivotAggregation
            Select Case token
                Case Nothing, "sum" : Return ExcelPivotAggregation.Sum
                Case "count" : Return ExcelPivotAggregation.Count
                Case "countNums" : Return ExcelPivotAggregation.CountNumbers
                Case "average" : Return ExcelPivotAggregation.Average
                Case "min" : Return ExcelPivotAggregation.Minimum
                Case "max" : Return ExcelPivotAggregation.Maximum
                Case Else : Throw UnsupportedOperation("Refreshing a PivotTable with aggregation " & token)
            End Select
        End Function

        Private Shared Function PivotTrue(element As DocumentFormat.OpenXml.OpenXmlElement, localName As String) As Boolean
            Dim value = PivotAttributeValue(element, localName)
            Return value = "1" OrElse value = "true"
        End Function

        Private Shared Function PivotFilterItems(cache As CacheField) As DocumentFormat.OpenXml.OpenXmlCompositeElement
            Dim grouped = cache.GetFirstChild(Of FieldGroup)()?.GetFirstChild(Of GroupItems)()
            If grouped IsNot Nothing Then Return grouped
            Return cache.GetFirstChild(Of SharedItems)()
        End Function

        Private Function ReadPivotDateGroups(cache As CacheField(), fields As String()) As IReadOnlyList(Of ExcelPivotDateGroup)
            Dim definitions As New List(Of ExcelPivotDateGroup)
            For index = 0 To cache.Length - 1
                Dim group = cache(index).GetFirstChild(Of FieldGroup)()
                If group Is Nothing OrElse Not group.HasChildren Then Continue For
                If group.GetFirstChild(Of DiscreteProperties)() IsNot Nothing Then Continue For
                Dim range = group.GetFirstChild(Of RangeProperties)()
                Dim baseField = PivotAttributeValue(group, "base")
                If range Is Nothing OrElse baseField Is Nothing Then
                    Throw UnsupportedOperation("Refreshing a PivotTable with this grouping")
                End If
                Dim period As ExcelPivotDatePeriod
                Select Case PivotAttributeValue(range, "groupBy")
                    Case Nothing, "range" : Continue For
                    Case "years" : period = ExcelPivotDatePeriod.Year
                    Case "quarters" : period = ExcelPivotDatePeriod.Quarter
                    Case "months" : period = ExcelPivotDatePeriod.Month
                    Case "days" : period = ExcelPivotDatePeriod.Day
                    Case "hours" : period = ExcelPivotDatePeriod.Hour
                    Case "minutes" : period = ExcelPivotDatePeriod.Minute
                    Case "seconds" : period = ExcelPivotDatePeriod.Second
                    Case Else : Throw UnsupportedOperation("Refreshing a PivotTable with this grouping interval")
                End Select
                Dim start As DateTime? = Nothing
                Dim finish As DateTime? = Nothing
                If {"0", "false"}.Contains(PivotAttributeValue(range, "autoStart")) Then start = Xml.XmlConvert.ToDateTime(
                    PivotAttributeValue(range, "startDate"), Xml.XmlDateTimeSerializationMode.Unspecified)
                If {"0", "false"}.Contains(PivotAttributeValue(range, "autoEnd")) Then finish = Xml.XmlConvert.ToDateTime(
                    PivotAttributeValue(range, "endDate"), Xml.XmlDateTimeSerializationMode.Unspecified)
                Dim interval = If(range.GroupInterval?.Value, 1.0)
                If interval < 1 OrElse interval > Integer.MaxValue OrElse interval <> System.Math.Truncate(interval) OrElse
                    (period <> ExcelPivotDatePeriod.Day AndAlso interval <> 1.0) Then
                    Throw UnsupportedOperation("Refreshing a PivotTable with this calendar grouping interval")
                End If
                definitions.Add(New ExcelPivotDateGroup(fields(PivotStoredFieldIndex(fields, baseField)), fields(index), period, start, finish, CInt(interval)))
            Next
            Return definitions
        End Function

        Private Shared Function ReadPivotCacheItem(items As DocumentFormat.OpenXml.OpenXmlCompositeElement, index As String) As Object
            Dim position As Integer
            If Not Integer.TryParse(index, position) OrElse position < 0 OrElse items Is Nothing OrElse position >= items.ChildElements.Count Then
                Throw New IO.InvalidDataException("A PivotTable report selection points outside the cache items.")
            End If
            Dim item = items.ChildElements(position)
            Dim value = PivotAttributeValue(item, "v")
            Select Case item.LocalName
                Case "m" : Return Nothing
                Case "s" : Return DecodeText(value)
                Case "b" : Return value = "1" OrElse value = "true"
                Case "n" : Return Xml.XmlConvert.ToDouble(value)
                Case "e" : Return New FormulaError(value)
                Case Else : Throw New NotSupportedException("The selected PivotTable filter uses an unsupported cache value.")
            End Select
        End Function

        Private Shared Function DecodePivotOptionalText(value As String) As String
            Return If(value Is Nothing, Nothing, DecodeText(value))
        End Function

        Private Function StoredPivotCaption(sheetName As String, row As Integer, column As Integer, fallback As String) As String
            Return If(TryCast(ReadCellValue(sheetName, row, column, GetCell(sheetName, row, column)), String), fallback)
        End Function

        Private Shared Function PivotStoredFieldIndex(fields As String(), index As String) As Integer
            Dim number As Integer
            If Not Integer.TryParse(index, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, number) OrElse
                number >= fields.Length Then Throw New IO.InvalidDataException("A PivotTable points outside the cache field list.")
            Return number
        End Function

        Private Shared Function PivotAttributeValue(element As DocumentFormat.OpenXml.OpenXmlElement, localName As String) As String
            Return element?.GetAttributes().FirstOrDefault(
                Function(attribute) attribute.LocalName = localName AndAlso attribute.NamespaceUri.Length = 0).Value
        End Function

        Private Function EditablePivotBounds(sheetName As String, existing As PivotTablePart) As ExcelRange
            Dim definition = existing.PivotTableDefinition
            If If(definition.Location?.ColumnsPerPage?.Value, 1UI) > 1UI Then
                Throw UnsupportedOperation("Editing a PivotTable with multiple report filter columns")
            End If
            If String.IsNullOrEmpty(definition.Location?.Reference?.Value) Then Throw New IO.InvalidDataException("A PivotTable has no report location.")
            Return New ExcelRange(sheetName, definition.Location.Reference.Value)
        End Function

    End Class

End Namespace