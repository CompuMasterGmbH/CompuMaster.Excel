Imports System.IO
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports X14 = DocumentFormat.OpenXml.Office2010.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const SlicerDrawingNamespace As String = "http://schemas.microsoft.com/office/drawing/2010/slicer"

        Private Function PreparePivotSlicerTransfers(assigned As Dictionary(Of String, String), destination As OpenXmlExcelDataOperations,
                                                  formulaMode As CopyWorksheetFormulaMode) As PivotSlicerTransferPlan
            Dim result As New PivotSlicerTransferPlan()
            If WorkbookPart.SlicerCacheParts.Any() OrElse WorkbookPart.WorksheetParts.Any(Function(part) part.SlicersParts.Any()) Then
                Dim sheets = WorkbookSheets()
                Dim controls = ReadPivotControls().Where(Function(control) Not control.IsTimeline).
                    ToDictionary(Function(control) control.Name, StringComparer.OrdinalIgnoreCase)
                Dim viewSheets As New Dictionary(Of String, HashSet(Of String))(StringComparer.OrdinalIgnoreCase)
                For Each sheet In sheets
                    Dim part = TryCast(WorkbookPart.GetPartById(sheet.Id.Value), WorksheetPart)
                    If part Is Nothing Then Continue For
                    Dim views = part.SlicersParts.SelectMany(Function(item) item.Slicers.Elements(Of X14.Slicer)()).ToArray()
                    If views.Length = 0 Then Continue For
                    Dim sheetName = sheet.Name.Value
                    For Each view In views
                        Dim cacheName = view.Cache?.Value
                        If String.IsNullOrEmpty(cacheName) Then
                            If assigned.ContainsKey(sheetName) Then Throw New InvalidDataException("A copied slicer view has no cache name.")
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
                    Dim viewNames = New HashSet(Of String)(views.Select(Function(view) view.Name?.Value), StringComparer.OrdinalIgnoreCase)
                    If views.Any(Function(view) String.IsNullOrEmpty(view.Cache?.Value) OrElse Not controls.ContainsKey(view.Cache.Value)) OrElse
                        viewNames.Count <> views.Length OrElse viewNames.Any(AddressOf String.IsNullOrEmpty) OrElse
                        Not part.SlicersParts.All(Function(item) Not item.Parts.Any() AndAlso Not item.ExternalRelationships.Any()) Then
                        Throw UnsupportedOperation("Copying a worksheet with an unsupported slicer view")
                    End If
                    Dim drawings = part.DrawingsPart?.WorksheetDrawing
                    Dim drawingViews = If(drawings?.Descendants().Where(AddressOf IsSlicerDrawing).
                        Select(Function(item) PivotAttributeValue(item, "name")), Enumerable.Empty(Of String)()).ToArray()
                    If drawingViews.Length <> viewNames.Count OrElse Not viewNames.SetEquals(drawingViews) Then
                        Throw UnsupportedOperation("Copying a slicer view without its matching drawing")
                    End If
                    result.Views.Add(part, viewNames)
                Next

                Dim targetNames As New HashSet(Of String)(destination.ReadPivotControls().Select(Function(control) control.Name), StringComparer.OrdinalIgnoreCase)
                Dim definedNames = destination.WorkbookPart.Workbook.DefinedNames
                If definedNames IsNot Nothing Then targetNames.UnionWith(definedNames.Elements(Of DefinedName)().Select(Function(item) item.Name.Value))
                Dim targetViews As New HashSet(Of String)(destination.WorkbookPart.WorksheetParts.SelectMany(Function(part) part.SlicersParts).
                    SelectMany(Function(part) part.Slicers.Elements(Of X14.Slicer)()).Select(Function(view) view.Name.Value), StringComparer.OrdinalIgnoreCase)
                For Each sourceView In result.Views.Values.SelectMany(Function(names) names)
                    If Not targetViews.Add(sourceView) Then Throw UnsupportedOperation("Copying a slicer with a conflicting view name in the destination workbook")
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
                        Throw UnsupportedOperation("Copying a slicer requires all of its views, local PivotTables and sources in the same Excel-compatible operation")
                    End If
                    If Not targetNames.Add(control.Name) Then Throw UnsupportedOperation("Copying a slicer with a conflicting cache name in the destination workbook")
                    result.Controls.Add(control)
                Next
            End If
            Return result
        End Function

        Private Shared Function IsSlicerDrawing(element As OpenXmlElement) As Boolean
            Return element.LocalName = "slicer" AndAlso element.NamespaceUri = SlicerDrawingNamespace
        End Function

        Private Shared Function IsSlicerWorksheetExtensionList(element As OpenXmlElement) As Boolean
            Return TypeOf element Is WorksheetExtensionList AndAlso element.HasChildren AndAlso
                element.ChildElements.All(Function(extension) TypeOf extension Is WorksheetExtension AndAlso
                    String.Equals(PivotAttributeValue(extension, "uri"), SlicerWorksheetExtensionUri, StringComparison.OrdinalIgnoreCase) AndAlso
                    extension.GetFirstChild(Of X14.SlicerList)() IsNot Nothing)
        End Function

        Private Sub ApplyPivotSlicerTransfers(book As WorkbookPart, plan As PivotSlicerTransferPlan,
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
                Dim targets = root.Element(PivotSlicerNamespace + "pivotTables")
                Dim originalCache As Uri = Nothing
                For Each target In targets.Elements(PivotSlicerNamespace + "pivotTable")
                    Dim originalSheet = sourceNamesById(CUInt(target.Attribute("tabId")))
                    Dim originalName = CStr(target.Attribute("name"))
                    Dim pivot = pivotPlans.SingleOrDefault(Function(item) SamePivotChartSource(
                        (Sheet:=originalSheet, Name:=originalName), item.OriginalSheet, item.Definition.Name.Value))
                    If pivot Is Nothing OrElse Not String.Equals(PivotCompatibilityCacheId(pivot.Cache.PivotCacheDefinition), control.CacheId,
                        StringComparison.Ordinal) OrElse (originalCache IsNot Nothing AndAlso originalCache <> pivot.Cache.Uri) Then
                        Throw New InvalidDataException("The slicer refers to inconsistent PivotTable caches.")
                    End If
                    originalCache = pivot.Cache.Uri
                    target.SetAttributeValue("tabId", targetIds(sheetNames(originalSheet)))
                    target.SetAttributeValue("name", pivot.Name)
                Next
                Dim id As UInteger
                If Not assignedCacheIds.TryGetValue(originalCache, id) Then
                    id = EnsureSlicerPivotCacheId(book, copiedCaches(originalCache).Part.PivotCacheDefinition, replaceExisting:=True)
                    assignedCacheIds.Add(originalCache, id)
                End If
                root.Element(PivotSlicerNamespace + "data").Element(PivotSlicerNamespace + "tabular").SetAttributeValue("pivotCacheId", id)
                Dim part = book.AddNewPart(Of SlicerCachePart)()
                part.SlicerCacheDefinition = New X14.SlicerCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
                part.SlicerCacheDefinition.Save()
                RegisterSlicerCache(book, part, control.Name)
            Next
        End Sub

        Private Shared Function IsSlicerWorkbookExtension(extension As OpenXmlElement) As Boolean
            If Not TypeOf extension Is WorkbookExtension OrElse extension.ChildElements.Count <> 1 Then Return False
            Dim content = extension.FirstChild
            If content.NamespaceUri <> PivotSlicerNamespace.NamespaceName Then Return False
            Return (content.LocalName = "workbookPr" AndAlso Not content.HasChildren) OrElse
                (TypeOf content Is X14.SlicerCaches AndAlso
                 String.Equals(PivotAttributeValue(extension, "uri"), SlicerWorkbookExtensionUri, StringComparison.OrdinalIgnoreCase))
        End Function

        Private Shared Function SlicerViewNames(sheet As WorksheetPart) As HashSet(Of String)
            Dim names As New HashSet(Of String)(sheet.SlicersParts.SelectMany(Function(part) part.Slicers.Elements(Of X14.Slicer)()).
                Select(Function(view) view.Name.Value), StringComparer.OrdinalIgnoreCase)
            Return If(names.Count = 0, Nothing, names)
        End Function

        Private Shared Sub RemoveTransferredSlicers(book As WorkbookPart, plan As PivotSlicerTransferPlan)
            If plan.Controls.Count = 0 Then Return
            Dim workbook = book.Workbook
            Dim extensions = workbook.GetFirstChild(Of WorkbookExtensionList)()
            Dim extension = extensions?.Elements(Of WorkbookExtension)().SingleOrDefault(
                Function(item) String.Equals(item.Uri?.Value, SlicerWorkbookExtensionUri, StringComparison.OrdinalIgnoreCase))
            Dim references = extension?.GetFirstChild(Of X14.SlicerCaches)()
            If references Is Nothing Then Throw New InvalidDataException("A moved slicer has no workbook cache reference list.")
            For Each control In plan.Controls
                Dim reference = references.Elements(Of X14.SlicerCache)().SingleOrDefault(Function(item) item.Id?.Value = control.Relationship)
                If reference Is Nothing Then Throw New InvalidDataException("A moved slicer has no workbook cache reference.")
                reference.Remove()
                book.DeletePart(control.Relationship)
                Dim definition = workbook.DefinedNames?.Elements(Of DefinedName)().SingleOrDefault(
                    Function(item) item.LocalSheetId Is Nothing AndAlso String.Equals(item.Name?.Value, control.Name, StringComparison.OrdinalIgnoreCase))
                If definition IsNot Nothing Then
                    If definition.Text <> "#N/A" Then Throw New InvalidDataException("A moved slicer shadows a workbook defined name.")
                    definition.Remove()
                End If
            Next
            If Not references.HasChildren Then extension.Remove()
            If Not extensions.HasChildren Then extensions.Remove()
        End Sub

        Private NotInheritable Class PivotSlicerTransferPlan
            Friend ReadOnly Views As New Dictionary(Of WorksheetPart, HashSet(Of String))
            Friend ReadOnly Controls As New List(Of PivotControl)
        End Class

    End Class

End Namespace