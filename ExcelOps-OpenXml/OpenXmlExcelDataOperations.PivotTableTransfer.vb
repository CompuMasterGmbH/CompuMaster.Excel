Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Function PreparePivotTransfers(assigned As Dictionary(Of String, String), destination As OpenXmlExcelDataOperations,
                                               move As Boolean,
                                               tables As ExcelTableTransferPlan,
                                               formulaMode As CopyWorksheetFormulaMode,
                                               retainedCaches As Dictionary(Of String, PivotTransfer)) As Dictionary(Of WorksheetPart, PivotTransfer())
            Dim usedNames As New HashSet(Of String)(destination.WorkbookPart.WorksheetParts.SelectMany(Function(part) part.PivotTableParts).
                Select(Function(part) part.PivotTableDefinition.Name.Value), StringComparer.OrdinalIgnoreCase)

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
                    Dim tableName = source?.Name?.Value
                    If tableName IsNot Nothing AndAlso tables.KnownNames.Contains(tableName) Then
                        sourceName = ResolvePivotTableSource(tableName).SheetName
                    End If
                    If Not transferred Then
                        PlanRetainedPivotSource(cache, sourceName, tableName, assigned, destination, tables, formulaMode, retainedCaches)
                        Continue For
                    End If
                    If part.Parts.Any(Function(item) item.OpenXmlPart IsNot cache) OrElse part.ExternalRelationships.Any() Then
                        Throw UnsupportedOperation("Transferring a PivotTable with additional report relationships")
                    End If
                    Dim plan = PreparePivotCacheTransfer(cache, source, sourceName, tableName, assigned, tables, formulaMode)
                    Dim original = definition.Name.Value
                    Dim candidate = original
                    Dim suffix = 2
                    While Not usedNames.Add(candidate)
                        Dim tag = "_" & suffix.ToString(Globalization.CultureInfo.InvariantCulture)
                        candidate = original.Substring(0, System.Math.Min(original.Length, 255 - tag.Length)) & tag
                        suffix += 1
                    End While
                    plan.Definition = definition
                    plan.OriginalSheet = name
                    plan.Name = candidate
                    plans.Add(plan)
                Next
                If plans.Count > 0 Then result.Add(sheet, plans.ToArray())
            Next
            Return result
        End Function

        Private Sub PlanRetainedPivotSource(cache As PivotTableCacheDefinitionPart, sourceName As String, tableName As String,
                                            assigned As Dictionary(Of String, String), destination As OpenXmlExcelDataOperations,
                                            tables As ExcelTableTransferPlan, formulaMode As CopyWorksheetFormulaMode,
                                            retainedCaches As Dictionary(Of String, PivotTransfer))
            Dim destinationSheet As String = Nothing
            If sourceName Is Nothing OrElse Not assigned.TryGetValue(sourceName, destinationSheet) Then Return
            Dim cacheId = WorkbookPart.GetIdOfPart(cache)
            If retainedCaches.ContainsKey(cacheId) Then Return
            If formulaMode <> CopyWorksheetFormulaMode.ExcelCompatible Then
                Throw UnsupportedOperation("Moving a retained PivotTable source requires an Excel-compatible operation")
            End If
            retainedCaches.Add(cacheId, New PivotTransfer With {.SourceSheet = destinationSheet,
                .SourceTable = If(tableName Is Nothing, Nothing, tables.Names(tableName)),
                .SourceLink = destination.TransferWorkbookPath(allowUnsaved:=False)})
        End Sub

        Private Function PreparePivotCacheTransfer(cache As PivotTableCacheDefinitionPart, source As WorksheetSource,
                                                   sourceName As String, tableName As String, assigned As Dictionary(Of String, String),
                                                   tables As ExcelTableTransferPlan, formulaMode As CopyWorksheetFormulaMode) As PivotTransfer
            If sourceName Is Nothing OrElse (tableName Is Nothing AndAlso source.Reference Is Nothing) Then
                Throw UnsupportedOperation("Transferring a PivotTable requires a worksheet range or a named Excel table")
            End If
            If cache.Parts.Any(Function(item) Not TypeOf item.OpenXmlPart Is PivotTableCacheRecordsPart) OrElse cache.ExternalRelationships.Any() Then
                Throw UnsupportedOperation("Transferring a PivotTable with additional cache relationships")
            End If
            Dim copiedSource As String = Nothing
            Dim copiedTable As String = Nothing
            Dim sourceLink As Uri = Nothing
            If assigned.TryGetValue(sourceName, copiedSource) Then
                If tableName IsNot Nothing Then copiedTable = tables.Names(tableName)
            Else
                If formulaMode <> CopyWorksheetFormulaMode.ExcelCompatible Then
                    Throw UnsupportedOperation("Transferring a PivotTable without its source requires an Excel-compatible operation")
                End If
                sourceLink = TransferWorkbookPath(allowUnsaved:=False)
                copiedSource = sourceName
            End If
            Return New PivotTransfer With {.Cache = cache, .SourceSheet = copiedSource, .SourceTable = copiedTable, .SourceLink = sourceLink}
        End Function

        Private Function PreparePivotChartTransfers(assigned As Dictionary(Of String, String),
                                                     pivots As Dictionary(Of WorksheetPart, PivotTransfer()),
                                                     formulaMode As CopyWorksheetFormulaMode, move As Boolean) As Dictionary(Of Uri, String)
            Dim result As New Dictionary(Of Uri, String)
            For Each reference In WorkbookSheets()
                Dim transferred = assigned.ContainsKey(reference.Name.Value)
                If Not transferred AndAlso Not move Then Continue For
                Dim sheet = WorkbookPart.GetPartById(reference.Id.Value)
                Dim drawing = If(TryCast(sheet, WorksheetPart)?.DrawingsPart, TryCast(sheet, ChartsheetPart)?.DrawingsPart)
                If drawing Is Nothing Then Continue For
                For Each chart In drawing.ChartParts
                    If chart.ChartSpace?.GetFirstChild(Of ChartXml.PivotSource)() Is Nothing Then Continue For
                    Dim source = LocalPivotChartSource(chart)
                    Dim target = pivots.SelectMany(Function(pair) pair.Value).
                        SingleOrDefault(Function(plan) SamePivotChartSource(source, plan.OriginalSheet, plan.Definition.Name.Value))
                    If Not transferred AndAlso target Is Nothing Then Continue For
                    If source.Sheet Is Nothing OrElse formulaMode <> CopyWorksheetFormulaMode.ExcelCompatible Then
                        Throw UnsupportedOperation("Transferring a PivotChart requires a local report reference and an Excel-compatible operation")
                    End If
                    ' A missing target name means the chart keeps a static snapshot of its displayed series.
                    result(chart.Uri) = If(transferred AndAlso target IsNot Nothing,
                        PivotChartSourceName(assigned(source.Sheet), target.Name), Nothing)
                Next
            Next
            Return result
        End Function

        Private Sub DetachTransferredPivotChart(chart As ChartXml.ChartSpace)
            chart.RemoveAllChildren(Of ChartXml.PivotSource)()
            For Each extension In chart.Descendants().Where(Function(item) item.LocalName = "ext" AndAlso
                String.Equals(PivotAttributeValue(item, "uri"), "{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}", StringComparison.OrdinalIgnoreCase)).ToArray()
                Dim container = extension.Parent
                extension.Remove()
                If Not container.HasChildren Then container.Remove()
            Next
            For Each formula In chart.Descendants(Of ChartXml.Formula)().ToArray()
                Dim reference = formula.Parent
                Dim parent = reference.Parent
                Dim cache = reference.GetFirstChild(Of ChartXml.StringCache)()
                Dim numbers = reference.GetFirstChild(Of ChartXml.NumberingCache)()
                Dim multiLevel = reference.GetFirstChild(Of ChartXml.MultiLevelStringCache)()
                If TypeOf parent Is ChartXml.CategoryAxisData AndAlso multiLevel IsNot Nothing Then
                    parent.ReplaceChild(FlattenTransferredPivotCategories(multiLevel), reference)
                ElseIf TypeOf parent Is ChartXml.SeriesText AndAlso cache IsNot Nothing Then
                    Dim caption = cache.Descendants(Of ChartXml.NumericValue)().FirstOrDefault()?.Text
                    parent.ReplaceChild(New ChartXml.NumericValue(If(caption, String.Empty)), reference)
                ElseIf TypeOf parent Is ChartXml.ChartText AndAlso cache IsNot Nothing Then
                    Dim caption = cache.Descendants(Of ChartXml.NumericValue)().FirstOrDefault()?.Text
                    Dim text As New DocumentFormat.OpenXml.Drawing.Text(If(caption, String.Empty))
                    parent.ReplaceChild(New ChartXml.RichText(New DocumentFormat.OpenXml.Drawing.BodyProperties(),
                        New DocumentFormat.OpenXml.Drawing.Paragraph(New DocumentFormat.OpenXml.Drawing.Run(text))), reference)
                ElseIf cache IsNot Nothing Then
                    parent.ReplaceChild(New ChartXml.StringLiteral(cache.ChildElements.Select(Function(item) item.CloneNode(True))), reference)
                ElseIf numbers IsNot Nothing Then
                    parent.ReplaceChild(New ChartXml.NumberLiteral(numbers.ChildElements.Select(Function(item) item.CloneNode(True))), reference)
                Else
                    Throw UnsupportedOperation("Transferring a PivotChart separately requires cached chart series data")
                End If
            Next
        End Sub

        Private Function FlattenTransferredPivotCategories(cache As ChartXml.MultiLevelStringCache) As ChartXml.StringLiteral
            Dim count = If(cache.PointCount?.Val?.Value, 0UI)
            Dim levels = cache.Elements(Of ChartXml.Level)().Reverse().Select(
                Function(level) level.Elements(Of ChartXml.StringPoint)().OrderBy(Function(point) point.Index?.Value).ToArray()).ToArray()
            Dim partLimit = System.Math.Min(PackageLoadLimits.MaxXmlPartBytes, PackageLoadLimits.MaxXmlPartCharacters)
            If count > 1048576UI OrElse (count > 0UI AndAlso levels.Length = 0) OrElse
                CLng(count) * System.Math.Max(24, levels.Length) > partLimit Then
                Throw New IO.InvalidDataException("A PivotChart category snapshot exceeds the Open XML chart limits.")
            End If
            If levels.SelectMany(Function(level) level).Any(Function(point) point.Index Is Nothing OrElse point.Index.Value >= count) Then
                Throw New IO.InvalidDataException("A PivotChart category cache contains an invalid point index.")
            End If
            Dim output As New ChartXml.StringLiteral(New ChartXml.PointCount With {.Val = count})
            Dim positions(levels.Length - 1) As Integer
            Dim captions(levels.Length - 1) As String
            Dim estimatedLength As Long
            For index = 0 To CInt(count) - 1
                For level = 0 To levels.Length - 1
                    Dim points = levels(level)
                    If level = levels.Length - 1 Then captions(level) = Nothing
                    While positions(level) < points.Length AndAlso points(positions(level)).Index.Value = CUInt(index)
                        captions(level) = points(positions(level)).NumericValue?.Text
                        positions(level) += 1
                    End While
                Next
                Dim caption = String.Join(" ", captions.Where(Function(value) Not String.IsNullOrEmpty(value)))
                estimatedLength += caption.Length + 24L
                If estimatedLength > partLimit Then Throw New IO.InvalidDataException("A PivotChart category snapshot exceeds the Open XML chart limits.")
                output.Append(New ChartXml.StringPoint(New ChartXml.NumericValue(caption)) With {.Index = CUInt(index)})
            Next
            Return output
        End Function

        Private Shared Sub RemapPivotNumberFormats(root As OpenXmlElement, styles As WorksheetStyleTransfer)
            If styles Is Nothing Then Return
            For Each item In root.Descendants()
                Dim id As UInteger
                If Not UInteger.TryParse(PivotAttributeValue(item, "numFmtId"), id) OrElse id < 164UI Then Continue For
                Dim mapped = styles.MapNumberFormat(id).ToString(Globalization.CultureInfo.InvariantCulture)
                item.SetAttribute(New OpenXmlAttribute("numFmtId", String.Empty, mapped))
            Next
        End Sub

        Private Shared Sub TransferWorksheetPivots(book As WorkbookPart, sheet As WorksheetPart, plans As PivotTransfer(),
                                                   attached As Dictionary(Of Uri, (Id As UInteger, Part As PivotTableCacheDefinitionPart)),
                                                   styles As WorksheetStyleTransfer)
            For Each plan In plans
                Dim cache As (Id As UInteger, Part As PivotTableCacheDefinitionPart)
                If Not attached.TryGetValue(plan.Cache.Uri, cache) Then
                    Dim references = book.Workbook.PivotCaches
                    If references Is Nothing Then
                        references = New PivotCaches()
                        book.Workbook.AddChild(references)
                    End If
                    cache = CopyTransferredPivotCache(book, plan, references, styles)
                    attached.Add(plan.Cache.Uri, cache)
                End If
                Dim definition = DirectCast(plan.Definition.CloneNode(True), PivotTableDefinition)
                definition.CacheId = cache.Id
                definition.Name = plan.Name
                RemapPivotNumberFormats(definition, styles)
                Dim part = sheet.AddNewPart(Of PivotTablePart)()
                part.AddPart(cache.Part)
                part.PivotTableDefinition = definition
                definition.Save()
            Next
        End Sub

        Private Shared Function CopyTransferredPivotCache(book As WorkbookPart, plan As PivotTransfer, references As OpenXmlCompositeElement,
                                                           styles As WorksheetStyleTransfer) As (Id As UInteger, Part As PivotTableCacheDefinitionPart)
            Dim id = book.Workbook.Descendants(Of PivotCache)().Select(Function(item) If(item.CacheId?.Value, 0UI)).DefaultIfEmpty().Max() + 1UI
            Dim copied = book.AddPart(plan.Cache)
            Dim source = copied.PivotCacheDefinition.CacheSource.GetFirstChild(Of WorksheetSource)()
            If plan.SourceLink IsNot Nothing Then
                SetTransferredPivotSourceLink(copied, plan)
            ElseIf plan.SourceTable Is Nothing Then
                source.Sheet = plan.SourceSheet
            Else
                source.Name = plan.SourceTable
                source.Sheet = Nothing
                source.Reference = Nothing
            End If
            RemapPivotNumberFormats(copied.PivotCacheDefinition, styles)
            If PivotCompatibilityCacheId(copied.PivotCacheDefinition) IsNot Nothing Then
                EnsurePivotControlCacheId(book, copied.PivotCacheDefinition, replaceExisting:=True)
            End If
            copied.PivotCacheDefinition.Save()
            references.AppendChild(New PivotCache With {.CacheId = id, .Id = book.GetIdOfPart(copied)})
            Return (id, copied)
        End Function

        Private Shared Sub RetargetRetainedPivotSources(book As WorkbookPart, caches As Dictionary(Of String, PivotTransfer))
            For Each entry In caches
                Dim cache = DirectCast(book.GetPartById(entry.Key), PivotTableCacheDefinitionPart)
                SetTransferredPivotSourceLink(cache, entry.Value)
                cache.PivotCacheDefinition.Save()
            Next
        End Sub

        Private Shared Sub SetTransferredPivotSourceLink(cache As PivotTableCacheDefinitionPart, plan As PivotTransfer)
            Dim source = cache.PivotCacheDefinition.CacheSource.GetFirstChild(Of WorksheetSource)()
            source.Sheet = plan.SourceSheet
            If plan.SourceTable IsNot Nothing Then
                source.Name = plan.SourceTable
                source.Reference = Nothing
            End If
            source.Id = cache.AddExternalRelationship(PivotRelationshipNamespace.NamespaceName & "/externalLinkPath", plan.SourceLink).Id
        End Sub

        Private NotInheritable Class PivotTransfer
            Friend Cache As PivotTableCacheDefinitionPart
            Friend Definition As PivotTableDefinition
            Friend OriginalSheet As String
            Friend SourceSheet As String
            Friend SourceTable As String
            Friend SourceLink As Uri
            Friend Name As String
        End Class

    End Class

End Namespace