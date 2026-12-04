Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Refreshes a classic external PivotTable using data supplied by the application.</summary>
        ''' <param name="sheetName">The report worksheet.</param>
        ''' <param name="name">The PivotTable name.</param>
        ''' <param name="sourceValues">A two-dimensional array with the original source headers in the first row and at least one data row.</param>
        ''' <remarks>Updates every report sharing the cache and retains the original workbook connection.
        ''' The application obtains the data. This method does not open or execute the workbook connection.</remarks>
        ''' <exception cref="NotSupportedException">The report does not use a supported flat database or text connection and classic layout.</exception>
        ''' <exception cref="ArgumentException">The supplied data does not match the ordered source fields or would cause the report to overlap existing content.</exception>
        Public Sub RefreshExternalPivotTable(sheetName As String, name As String, sourceValues As Object(,))
            If sourceValues Is Nothing Then Throw New ArgumentNullException(NameOf(sourceValues))
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(sheetName)
                Dim existing = RequireWorksheetPivot(worksheet, name)
                Dim part = existing.PivotTableCacheDefinitionPart
                Dim cache = part?.PivotCacheDefinition
                If Not IsClassicExternalPivotSource(cache) OrElse
                    part.Parts.Any(Function(item) Not TypeOf item.OpenXmlPart Is PivotTableCacheRecordsPart) OrElse
                    part.ExternalRelationships.Any() OrElse LinkedPivotControls(part).Any() Then
                    Throw UnsupportedOperation("Refreshing PivotTable data for this external connection, cache or control")
                End If
                Dim data = PrepareExternalPivotValues(cache, sourceValues)
                RefreshSharedWorksheetPivot(existing, FormulaCalculationMode.UseCachedValueOnly, externalData:=data)
            End Using
        End Sub

        Private Function PivotSourceConnection(cache As PivotCacheDefinition) As Connection
            Dim id = cache?.CacheSource?.ConnectionId?.Value
            If Not id.HasValue Then Return Nothing
            Return WorkbookPart.ConnectionsPart?.Connections?.Elements(Of Connection)().FirstOrDefault(
                Function(item) item.Id IsNot Nothing AndAlso item.Id.Value = id.Value)
        End Function

        Private Function IsClassicExternalPivotSource(cache As PivotCacheDefinition) As Boolean
            Dim source = cache?.CacheSource
            If source?.Type?.InnerText <> "external" OrElse source.HasChildren OrElse
                cache.CacheFields Is Nothing OrElse cache.CacheHierarchies IsNot Nothing OrElse cache.Kpis IsNot Nothing OrElse
                cache.TupleCache IsNot Nothing OrElse cache.MeasureGroups IsNot Nothing OrElse cache.CalculatedMembers IsNot Nothing Then Return False
            Dim connection = PivotSourceConnection(cache)
            If connection Is Nothing OrElse If(connection.Deleted?.Value, False) OrElse
                (connection.DatabaseProperties Is Nothing AndAlso connection.TextProperties Is Nothing) Then Return False
            Dim metadata = ReadWorkbookConnection(connection)
            Return Not metadata.IsOlap AndAlso Not metadata.ConnectsToDataModel
        End Function

        Private Function PrepareExternalPivotValues(cache As PivotCacheDefinition, sourceValues As Object(,)) As ExternalPivotValues
            Dim rowCount = sourceValues.GetLength(0)
            Dim columnCount = sourceValues.GetLength(1)
            Dim fields = cache.CacheFields.Elements(Of CacheField)().Where(Function(field) If(field.DatabaseField?.Value, True)).
                Select(Function(field) DecodeText(field.Name?.Value)).ToArray()
            If rowCount < 2 OrElse columnCount = 0 OrElse columnCount <> fields.Length Then
                Throw New ArgumentException("Supply the original PivotTable headers and at least one data row.", NameOf(sourceValues))
            End If
            ValidateCoordinates(rowCount - 1, columnCount - 1)
            ValidatePivotSourceSize(rowCount - 1L, columnCount)
            Dim firstRow = sourceValues.GetLowerBound(0)
            Dim firstColumn = sourceValues.GetLowerBound(1)
            Dim values(rowCount - 1, columnCount - 1) As Object
            Dim calendarColumns(columnCount - 1) As Integer
            Dim date1904 = If(WorkbookPart.Workbook.WorkbookProperties?.Date1904?.Value, False)
            For column = 0 To columnCount - 1
                Dim header = TryCast(sourceValues(firstRow, firstColumn + column), String)
                If Not String.Equals(header, fields(column), StringComparison.OrdinalIgnoreCase) Then
                    Throw New ArgumentException("The supplied headers must match the PivotTable source field names and order.", NameOf(sourceValues))
                End If
                values(0, column) = fields(column)
                For row = 1 To rowCount - 1
                    Dim value = sourceValues(firstRow + row, firstColumn + column)
                    If TypeOf value Is DateTime Then
                        Dim timestamp = DirectCast(value, DateTime)
                        value = PivotDateSerial(timestamp, date1904) + timestamp.TimeOfDay.TotalDays
                        calendarColumns(column) += 1
                    Else
                        value = NormalizePivotScalar(If(value Is DBNull.Value, Nothing, value))
                    End If
                    values(row, column) = value
                Next
            Next
            Return New ExternalPivotValues With {.Values = values, .DateCounts = calendarColumns, .Date1904 = date1904}
        End Function

        Private Function PrepareExternalPivot(worksheet As WorksheetPart, sheetName As String, existing As PivotTablePart,
                                              layout As ExcelPivotTableLayout, data As ExternalPivotValues) As PivotChange
            Dim oldBounds = EditablePivotBounds(sheetName, existing)
            Dim cache = existing.PivotTableCacheDefinitionPart.PivotCacheDefinition
            Dim values = DirectCast(data.Values.Clone(), Object(,))
            Dim report = BuildPivotReportFromValues(existing.PivotTableDefinition.Name.Value, Nothing, Nothing,
                oldBounds.AddressStart, layout, values, data.DateCounts, data.Date1904)
            report.ExternalCache = cache
            Return PreparePivotChange(worksheet, existing, oldBounds, cache, report)
        End Function

        Private NotInheritable Class ExternalPivotValues
            Friend Values As Object(,)
            Friend DateCounts As Integer()
            Friend Date1904 As Boolean
        End Class

    End Class

End Namespace
