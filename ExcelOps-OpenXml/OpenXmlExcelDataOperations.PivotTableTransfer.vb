Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotTransfers(assigned As Dictionary(Of String, String), destination As OpenXmlExcelDataOperations,
                                               move As Boolean) As Dictionary(Of WorksheetPart, PivotTransfer())
            Dim usedNames As New HashSet(Of String)(destination.WorkbookPart.WorksheetParts.SelectMany(Function(part) part.PivotTableParts).
                Select(Function(part) part.PivotTableDefinition.Name.Value), StringComparer.OrdinalIgnoreCase)
            For Each reference In WorkbookSheets().Where(Function(sheet) assigned.ContainsKey(sheet.Name.Value))
                Dim part = WorkbookPart.GetPartById(reference.Id.Value)
                Dim drawing = If(TryCast(part, WorksheetPart)?.DrawingsPart, TryCast(part, ChartsheetPart)?.DrawingsPart)
                If drawing IsNot Nothing AndAlso drawing.ChartParts.Any(Function(chart) LocalPivotChartSource(chart).Name IsNot Nothing) Then
                    Throw UnsupportedOperation("Transferring a worksheet or chart sheet containing a linked PivotChart")
                End If
            Next
            Dim linkedCharts = PivotChartParts(WorkbookPart).Select(AddressOf LocalPivotChartSource).ToArray()
            Dim result As New Dictionary(Of WorksheetPart, PivotTransfer())
            For Each reference In WorkbookSheets()
                Dim name = reference.Name.Value
                Dim sheet = TryCast(WorkbookPart.GetPartById(reference.Id.Value), WorksheetPart)
                If sheet Is Nothing Then Continue For
                Dim transferred = assigned.ContainsKey(name)
                If Not transferred AndAlso Not move Then Continue For
                Dim plans As New List(Of PivotTransfer)
                For Each part In sheet.PivotTableParts
                    Dim cache = part.PivotTableCacheDefinitionPart
                    Dim definition = part.PivotTableDefinition
                    Dim source = LocalPivotWorksheetSource(cache?.PivotCacheDefinition)
                    Dim sourceName = source?.Sheet?.Value
                    If Not transferred Then
                        If sourceName IsNot Nothing AndAlso assigned.ContainsKey(sourceName) Then
                            Throw UnsupportedOperation("Moving the source of a PivotTable that remains in the original workbook")
                        End If
                        Continue For
                    End If
                    If LinkedPivotControls(cache).Any() OrElse
                        linkedCharts.Any(Function(chart) SamePivotChartSource(chart, name, definition.Name.Value)) Then
                        Throw UnsupportedOperation("Transferring a PivotTable bound to a PivotChart, slicer or timeline")
                    End If
                    Dim copiedSource As String = Nothing
                    If sourceName Is Nothing OrElse source.Reference Is Nothing OrElse source.Name IsNot Nothing OrElse
                        Not assigned.TryGetValue(sourceName, copiedSource) Then
                        Throw UnsupportedOperation("Transferring a PivotTable requires its worksheet source range to move or copy in the same operation")
                    End If
                    If part.Parts.Any(Function(item) item.OpenXmlPart IsNot cache) OrElse part.ExternalRelationships.Any() OrElse
                        cache.Parts.Any(Function(item) Not TypeOf item.OpenXmlPart Is PivotTableCacheRecordsPart) OrElse
                        cache.ExternalRelationships.Any() Then
                        Throw UnsupportedOperation("Transferring a PivotTable with additional cache or report relationships")
                    End If
                    If HasCustomPivotNumberFormats(definition) OrElse HasCustomPivotNumberFormats(cache.PivotCacheDefinition) Then
                        Throw UnsupportedOperation("Transferring a PivotTable with custom field number formats")
                    End If
                    Dim original = definition.Name.Value
                    Dim candidate = original
                    Dim suffix = 2
                    While Not usedNames.Add(candidate)
                        Dim tag = "_" & suffix.ToString(Globalization.CultureInfo.InvariantCulture)
                        candidate = original.Substring(0, System.Math.Min(original.Length, 255 - tag.Length)) & tag
                        suffix += 1
                    End While
                    plans.Add(New PivotTransfer With {.Cache = cache, .Definition = definition, .SourceSheet = copiedSource, .Name = candidate})
                Next
                If plans.Count > 0 Then result.Add(sheet, plans.ToArray())
            Next
            Return result
        End Function

        Private Shared Function HasCustomPivotNumberFormats(root As DocumentFormat.OpenXml.OpenXmlElement) As Boolean
            Return root.Descendants().Any(
                Function(item)
                    Dim number As UInteger
                    Return UInteger.TryParse(PivotAttributeValue(item, "numFmtId"), number) AndAlso number >= 164UI
                End Function)
        End Function

        Private Shared Sub TransferWorksheetPivots(book As WorkbookPart, sheet As WorksheetPart, plans As PivotTransfer(),
                                                   attached As Dictionary(Of Uri, (Id As UInteger, Part As PivotTableCacheDefinitionPart)))
            For Each plan In plans
                Dim cache As (Id As UInteger, Part As PivotTableCacheDefinitionPart)
                If Not attached.TryGetValue(plan.Cache.Uri, cache) Then
                    Dim references = book.Workbook.PivotCaches
                    If references Is Nothing Then
                        references = New PivotCaches()
                        book.Workbook.AddChild(references)
                    End If
                    Dim id = references.Elements(Of PivotCache)().Select(Function(item) If(item.CacheId?.Value, 0UI)).DefaultIfEmpty().Max() + 1UI
                    Dim copied = book.AddPart(plan.Cache)
                    Dim source = copied.PivotCacheDefinition.CacheSource.GetFirstChild(Of WorksheetSource)()
                    source.Sheet = plan.SourceSheet
                    copied.PivotCacheDefinition.Save()
                    references.AppendChild(New PivotCache With {.CacheId = id, .Id = book.GetIdOfPart(copied)})
                    cache = (id, copied)
                    attached.Add(plan.Cache.Uri, cache)
                End If
                Dim definition = DirectCast(plan.Definition.CloneNode(True), PivotTableDefinition)
                definition.CacheId = cache.Id
                definition.Name = plan.Name
                Dim part = sheet.AddNewPart(Of PivotTablePart)()
                part.AddPart(cache.Part)
                part.PivotTableDefinition = definition
                definition.Save()
            Next
        End Sub

        Private NotInheritable Class PivotTransfer
            Friend Cache As PivotTableCacheDefinitionPart
            Friend Definition As PivotTableDefinition
            Friend SourceSheet As String
            Friend Name As String
        End Class

    End Class

End Namespace