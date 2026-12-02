Imports System.IO
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports X14 = DocumentFormat.OpenXml.Office2010.Excel
Imports X15 = DocumentFormat.OpenXml.Office2013.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const SlicerDrawingNamespace As String = "http://schemas.microsoft.com/office/drawing/2010/slicer"
        Private Const TimelineDrawingNamespace As String = "http://schemas.microsoft.com/office/drawing/2012/timeslicer"
        Private Const TimelineWorksheetExtensionUri As String = "{7E03D99C-DC04-49D9-9315-930204A7B6E9}"
        Private Const TimelineWorkbookExtensionUri As String = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}"

        Private Function PreparePivotControlTransfers(assigned As Dictionary(Of String, String), destination As OpenXmlExcelDataOperations,
                                                     formulaMode As CopyWorksheetFormulaMode) As PivotControlTransferPlan
            Dim result As New PivotControlTransferPlan()
            If WorkbookPart.SlicerCacheParts.Any() OrElse WorkbookPart.TimeLineCacheParts.Any() OrElse
                WorkbookPart.WorksheetParts.Any(Function(part) part.Parts.Any(Function(item) IsPivotControlViewPart(item.OpenXmlPart))) Then
                Dim sheets = WorkbookSheets()
                Dim controls = ReadPivotControls().
                    ToDictionary(Function(control) control.Name, StringComparer.OrdinalIgnoreCase)
                Dim viewSheets As New Dictionary(Of String, HashSet(Of String))(StringComparer.OrdinalIgnoreCase)
                For Each sheet In sheets
                    Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                    If part Is Nothing Then Continue For
                    Dim views = PivotControlViews(part).ToArray()
                    If views.Length = 0 Then Continue For
                    Dim sheetName = sheet.Name.Value
                    For Each view In views
                        Dim cacheName = view.Cache
                        If String.IsNullOrEmpty(cacheName) Then
                            If assigned.ContainsKey(sheetName) Then Throw New InvalidDataException("A copied PivotTable control view has no cache name.")
                            Continue For
                        End If
                        Dim existing As HashSet(Of String) = Nothing
                        If Not viewSheets.TryGetValue(cacheName, existing) Then
                            existing = New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                            viewSheets.Add(cacheName, existing)
                        End If
                        existing.Add(sheetName)
                    Next
                    If Not assigned.ContainsKey(sheetName) Then Continue For
                    Dim viewNames = New HashSet(Of String)(views.Select(Function(view) view.Name), StringComparer.OrdinalIgnoreCase)
                    If views.Any(Function(view) String.IsNullOrEmpty(view.Cache) OrElse Not controls.ContainsKey(view.Cache) OrElse
                        controls(view.Cache).IsTimeline <> view.IsTimeline) OrElse
                        viewNames.Count <> views.Length OrElse viewNames.Any(AddressOf String.IsNullOrEmpty) OrElse
                        part.Parts.Any(Function(item) IsPivotControlViewPart(item.OpenXmlPart) AndAlso
                            (item.OpenXmlPart.Parts.Any() OrElse item.OpenXmlPart.ExternalRelationships.Any() OrElse item.OpenXmlPart.HyperlinkRelationships.Any())) Then
                        Throw UnsupportedOperation("Copying a worksheet with an unsupported PivotTable control view")
                    End If
                    Dim drawings = part.DrawingsPart?.WorksheetDrawing
                    Dim drawingViews = If(drawings?.Descendants().Where(AddressOf IsPivotControlDrawing).
                        Select(Function(item) PivotAttributeValue(item, "name")), Enumerable.Empty(Of String)()).ToArray()
                    If drawingViews.Length <> viewNames.Count OrElse Not viewNames.SetEquals(drawingViews) Then
                        Throw UnsupportedOperation("Copying a PivotTable control view without its matching drawing")
                    End If
                    result.Views.Add(part, viewNames)
                Next

                Dim targetNames As New HashSet(Of String)(destination.ReadPivotControls().Select(Function(control) control.Name), StringComparer.OrdinalIgnoreCase)
                Dim definedNames = destination.WorkbookPart.Workbook.DefinedNames
                If definedNames IsNot Nothing Then targetNames.UnionWith(definedNames.Elements(Of DefinedName)().Select(Function(item) item.Name.Value))
                Dim targetViews As New HashSet(Of String)(destination.WorkbookPart.WorksheetParts.SelectMany(AddressOf PivotControlViews).
                    Select(Function(view) view.Name), StringComparer.OrdinalIgnoreCase)
                For Each sourceView In result.Views.Values.SelectMany(Function(names) names)
                    If Not targetViews.Add(sourceView) Then Throw UnsupportedOperation("Copying a PivotTable control with a conflicting view name in the destination workbook")
                Next
                For Each control In controls.Values
                    Dim sourceViews As HashSet(Of String) = Nothing
                    viewSheets.TryGetValue(control.Name, sourceViews)
                    Dim related = control.Targets.Select(
                        Function(target) sheets.SingleOrDefault(Function(sheet) sheet.SheetId.Value = target.Sheet.Value)).ToArray()
                    If Not related.Any(Function(sheet) sheet IsNot Nothing AndAlso assigned.ContainsKey(sheet.Name.Value)) AndAlso
                        (sourceViews Is Nothing OrElse Not sourceViews.Any(Function(name) assigned.ContainsKey(name))) Then Continue For
                    If formulaMode <> CopyWorksheetFormulaMode.ExcelCompatible OrElse control.CacheId Is Nothing OrElse
                        sourceViews Is Nothing OrElse Not sourceViews.All(Function(name) assigned.ContainsKey(name)) OrElse
                        related.Any(Function(sheet) sheet Is Nothing OrElse Not assigned.ContainsKey(sheet.Name.Value)) Then
                        Throw UnsupportedOperation("Copying a PivotTable control requires all of its views, local PivotTables and sources in the same Excel-compatible operation")
                    End If
                    If Not targetNames.Add(control.Name) Then Throw UnsupportedOperation("Copying a PivotTable control with a conflicting cache name in the destination workbook")
                    result.Controls.Add(control)
                Next
            End If
            Return result
        End Function

        Private Shared Function IsPivotControlDrawing(element As OpenXmlElement) As Boolean
            Return (element.LocalName = "slicer" AndAlso element.NamespaceUri = SlicerDrawingNamespace) OrElse
                (element.LocalName = "timeslicer" AndAlso element.NamespaceUri = TimelineDrawingNamespace)
        End Function

        Private Shared Function IsPivotControlViewPart(part As OpenXmlPart) As Boolean
            Return TypeOf part Is SlicersPart OrElse TypeOf part Is TimeLinePart
        End Function

        Private Shared Function PivotControlViews(sheet As WorksheetPart) As IEnumerable(Of (Name As String, Cache As String, IsTimeline As Boolean))
            Return sheet.SlicersParts.SelectMany(Function(part) part.Slicers.Elements(Of X14.Slicer)()).
                Select(Function(view) (Name:=view.Name?.Value, Cache:=view.Cache?.Value, IsTimeline:=False)).
                Concat(sheet.TimeLineParts.SelectMany(Function(part) part.Timelines.Elements(Of X15.Timeline)()).
                    Select(Function(view) (Name:=view.Name?.Value, Cache:=view.Cache?.Value, IsTimeline:=True)))
        End Function

        Private Shared Function IsPivotControlWorksheetExtensionList(element As OpenXmlElement) As Boolean
            Return TypeOf element Is WorksheetExtensionList AndAlso element.HasChildren AndAlso
                element.ChildElements.All(Function(extension) TypeOf extension Is WorksheetExtension AndAlso
                    ((String.Equals(PivotAttributeValue(extension, "uri"), SlicerWorksheetExtensionUri, StringComparison.OrdinalIgnoreCase) AndAlso
                        TypeOf extension.FirstChild Is X14.SlicerList) OrElse
                     (String.Equals(PivotAttributeValue(extension, "uri"), TimelineWorksheetExtensionUri, StringComparison.OrdinalIgnoreCase) AndAlso
                        TypeOf extension.FirstChild Is X15.TimelineReferences)) AndAlso extension.ChildElements.Count = 1)
        End Function

        Private Sub ApplyPivotControlTransfers(book As WorkbookPart, plan As PivotControlTransferPlan,
                                          sheetNames As Dictionary(Of String, String), pivots As Dictionary(Of WorksheetPart, PivotTransfer()),
                                          copiedCaches As Dictionary(Of Uri, (Id As UInteger, Part As PivotTableCacheDefinitionPart)))
            If plan.Controls.Count = 0 Then Return
            Dim sourceNamesById = WorkbookSheets().ToDictionary(Function(sheet) sheet.SheetId.Value, Function(sheet) sheet.Name.Value)
            Dim targetIds = book.Workbook.Sheets.Elements(Of Sheet)().ToDictionary(
                Function(sheet) sheet.Name.Value, Function(sheet) sheet.SheetId.Value, StringComparer.OrdinalIgnoreCase)
            Dim pivotPlans = pivots.Values.SelectMany(Function(items) items).ToArray()
            Dim assignedCacheIds As New Dictionary(Of Uri, UInteger)
            For Each control In plan.Controls
                Dim root = New XElement(control.Root)
                Dim ns = If(control.IsTimeline, PivotTimelineNamespace, PivotSlicerNamespace)
                Dim targets = root.Element(ns + "pivotTables")
                Dim originalCache As Uri = Nothing
                For Each target In targets.Elements(ns + "pivotTable")
                    Dim originalSheet = sourceNamesById(CUInt(target.Attribute("tabId")))
                    Dim originalName = CStr(target.Attribute("name"))
                    Dim pivot = pivotPlans.SingleOrDefault(Function(item) SamePivotChartSource(
                        (Sheet:=originalSheet, Name:=originalName), item.OriginalSheet, item.Definition.Name.Value))
                    If pivot Is Nothing OrElse Not String.Equals(PivotCompatibilityCacheId(pivot.Cache.PivotCacheDefinition), control.CacheId,
                        StringComparison.Ordinal) OrElse (originalCache IsNot Nothing AndAlso originalCache <> pivot.Cache.Uri) Then
                        Throw New InvalidDataException("The PivotTable control refers to inconsistent PivotTable caches.")
                    End If
                    originalCache = pivot.Cache.Uri
                    target.SetAttributeValue("tabId", targetIds(sheetNames(originalSheet)))
                    target.SetAttributeValue("name", pivot.Name)
                Next
                Dim id As UInteger
                If Not assignedCacheIds.TryGetValue(originalCache, id) Then
                    id = EnsurePivotControlCacheId(book, copiedCaches(originalCache).Part.PivotCacheDefinition, replaceExisting:=True)
                    assignedCacheIds.Add(originalCache, id)
                End If
                If control.IsTimeline Then
                    root.Element(ns + "state").SetAttributeValue("pivotCacheId", id)
                    Dim part = book.AddNewPart(Of TimeLineCachePart)()
                    part.TimelineCacheDefinition = New X15.TimelineCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
                    part.TimelineCacheDefinition.Save()
                    RegisterPivotControlCache(book, part, control.Name, timeline:=True)
                Else
                    root.Element(ns + "data").Element(ns + "tabular").SetAttributeValue("pivotCacheId", id)
                    Dim part = book.AddNewPart(Of SlicerCachePart)()
                    part.SlicerCacheDefinition = New X14.SlicerCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
                    part.SlicerCacheDefinition.Save()
                    RegisterPivotControlCache(book, part, control.Name, timeline:=False)
                End If
            Next
        End Sub

        Private Shared Function IsPivotControlWorkbookExtension(extension As OpenXmlElement) As Boolean
            If Not TypeOf extension Is WorkbookExtension OrElse extension.ChildElements.Count <> 1 Then Return False
            Dim content = extension.FirstChild
            Dim uri = PivotAttributeValue(extension, "uri")
            Return (content.NamespaceUri = PivotSlicerNamespace.NamespaceName AndAlso content.LocalName = "workbookPr" AndAlso Not content.HasChildren) OrElse
                (TypeOf content Is X14.SlicerCaches AndAlso String.Equals(uri, SlicerWorkbookExtensionUri, StringComparison.OrdinalIgnoreCase)) OrElse
                (TypeOf content Is X15.TimelineCacheReferences AndAlso String.Equals(uri, TimelineWorkbookExtensionUri, StringComparison.OrdinalIgnoreCase))
        End Function

        Private Shared Function PivotControlViewNames(sheet As WorksheetPart) As HashSet(Of String)
            Dim names As New HashSet(Of String)(PivotControlViews(sheet).Select(Function(view) view.Name), StringComparer.OrdinalIgnoreCase)
            Return If(names.Count = 0, Nothing, names)
        End Function

        Private Shared Function FindPivotControlCacheExtension(extensions As WorkbookExtensionList, uri As String) As WorkbookExtension
            Return extensions?.Elements(Of WorkbookExtension)().SingleOrDefault(
                Function(item) String.Equals(item.Uri?.Value, uri, StringComparison.OrdinalIgnoreCase))
        End Function

        Private Shared Sub RegisterPivotControlCache(book As WorkbookPart, part As OpenXmlPart, name As String, timeline As Boolean)
            Dim workbook = book.Workbook
            Dim extensions = workbook.GetFirstChild(Of WorkbookExtensionList)()
            If extensions Is Nothing Then
                extensions = New WorkbookExtensionList()
                workbook.AddChild(extensions)
            End If
            Dim uri = If(timeline, TimelineWorkbookExtensionUri, SlicerWorkbookExtensionUri)
            Dim extension = FindPivotControlCacheExtension(extensions, uri)
            If extension Is Nothing Then
                extension = extensions.AppendChild(New WorkbookExtension With {.Uri = uri})
            End If
            If timeline Then
                Dim list = extension.GetFirstChild(Of X15.TimelineCacheReferences)()
                If list Is Nothing Then list = extension.AppendChild(New X15.TimelineCacheReferences())
                list.AppendChild(New X15.TimelineCacheReference With {.Id = book.GetIdOfPart(part)})
            Else
                Dim list = extension.GetFirstChild(Of X14.SlicerCaches)()
                If list Is Nothing Then list = extension.AppendChild(New X14.SlicerCaches())
                list.AppendChild(New X14.SlicerCache With {.Id = book.GetIdOfPart(part)})
            End If
            If workbook.DefinedNames Is Nothing Then workbook.AddChild(New DefinedNames())
            Dim existing = workbook.DefinedNames.Elements(Of DefinedName)().FirstOrDefault(
                Function(item) item.LocalSheetId Is Nothing AndAlso String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
            If existing Is Nothing Then
                workbook.DefinedNames.AppendChild(New DefinedName("#N/A") With {.Name = name})
            ElseIf existing.Text <> "#N/A" Then
                Throw New ArgumentException("The PivotTable control cache name conflicts with a workbook defined name.", NameOf(name))
            End If
        End Sub

        Private Shared Sub RemoveTransferredPivotControls(book As WorkbookPart, plan As PivotControlTransferPlan)
            If plan.Controls.Count = 0 Then Return
            Dim workbook = book.Workbook
            Dim extensions = workbook.GetFirstChild(Of WorkbookExtensionList)()
            For Each control In plan.Controls
                Dim uri = If(control.IsTimeline, TimelineWorkbookExtensionUri, SlicerWorkbookExtensionUri)
                Dim extension = FindPivotControlCacheExtension(extensions, uri)
                Dim reference As OpenXmlElement
                If control.IsTimeline Then
                    reference = extension?.GetFirstChild(Of X15.TimelineCacheReferences)()?.Elements(Of X15.TimelineCacheReference)().
                        SingleOrDefault(Function(item) item.Id?.Value = control.Relationship)
                Else
                    reference = extension?.GetFirstChild(Of X14.SlicerCaches)()?.Elements(Of X14.SlicerCache)().
                        SingleOrDefault(Function(item) item.Id?.Value = control.Relationship)
                End If
                If reference Is Nothing Then Throw New InvalidDataException("A moved PivotTable control has no workbook cache reference.")
                Dim references = reference.Parent
                reference.Remove()
                book.DeletePart(control.Relationship)
                If Not references.HasChildren Then extension.Remove()
                Dim definition = workbook.DefinedNames?.Elements(Of DefinedName)().SingleOrDefault(
                    Function(item) item.LocalSheetId Is Nothing AndAlso String.Equals(item.Name?.Value, control.Name, StringComparison.OrdinalIgnoreCase))
                If definition IsNot Nothing Then
                    If definition.Text <> "#N/A" Then Throw New InvalidDataException("A moved PivotTable control shadows a workbook defined name.")
                    definition.Remove()
                End If
            Next
            If Not extensions.HasChildren Then extensions.Remove()
        End Sub

        Private NotInheritable Class PivotControlTransferPlan
            Friend ReadOnly Views As New Dictionary(Of WorksheetPart, HashSet(Of String))
            Friend ReadOnly Controls As New List(Of PivotControl)
        End Class

    End Class

End Namespace