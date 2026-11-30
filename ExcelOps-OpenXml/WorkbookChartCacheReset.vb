Imports System.IO
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet
Imports DocumentFormat.OpenXml.Packaging
Imports ChartXml = DocumentFormat.OpenXml.Drawing.Charts

Namespace ExcelOps

    Friend Module WorkbookChartCacheReset
        Private Const ChartNamespace As String = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        Private Const Chart2012Namespace As String = "http://schemas.microsoft.com/office/drawing/2012/chart"
        Private Const ChartExNamespace As String = "http://schemas.microsoft.com/office/drawing/2014/chartex"
        Private Const RelationshipNamespace As String = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        Private Const SpreadsheetDrawingNamespace As String = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"

        Friend Sub ClearSerializedCalculationCaches(output As Stream)
            output.Position = 0
            Using document = SpreadsheetDocument.Open(output, True, New OpenSettings With {.AutoSave = False})
                Dim workbook = document.WorkbookPart
                ClearSavedChartCaches(workbook)
                For Each sheet In workbook.WorksheetParts
                    Dim removed As Boolean
                    For Each cell In sheet.Worksheet.Descendants(Of Cell)()
                        If cell.CellFormula Is Nothing OrElse (cell.CellValue Is Nothing AndAlso cell.InlineString Is Nothing) Then Continue For
                        cell.CellValue = Nothing
                        cell.InlineString = Nothing
                        cell.DataType = Nothing
                        cell.ValueMetaIndex = Nothing
                        removed = True
                    Next
                    If removed Then sheet.Worksheet.Save()
                Next
                If workbook.CalculationChainPart IsNot Nothing Then workbook.DeletePart(workbook.CalculationChainPart)
                If workbook.Workbook.CalculationProperties Is Nothing Then workbook.Workbook.CalculationProperties = New CalculationProperties()
                workbook.Workbook.CalculationProperties.FullCalculationOnLoad = True
                workbook.Workbook.Save()
            End Using
            output.Position = 0
        End Sub

        Friend Sub ClearSavedChartCaches(workbook As WorkbookPart)
            Dim drawings = workbook.WorksheetParts.Select(Function(sheet) sheet.DrawingsPart).
                Concat(workbook.ChartsheetParts.Select(Function(sheet) sheet.DrawingsPart)).
                Where(Function(drawing) drawing IsNot Nothing).Distinct().ToArray()

            For Each chart In drawings.SelectMany(Function(drawing) drawing.ChartParts).Distinct()
                If chart.ChartSpace IsNot Nothing AndAlso RemoveDataCaches(chart.ChartSpace) Then chart.ChartSpace.Save()
            Next

            For Each chart In drawings.SelectMany(Function(drawing) drawing.GetPartsOfType(Of ExtendedChartPart)()).Distinct()
                Dim space = chart.ChartSpace
                If space Is Nothing Then Continue For
                Dim changed = RemoveDataCaches(space)
                Dim preview = space.GetAttributes().FirstOrDefault(
                    Function(attribute) attribute.LocalName = "fallbackImg" AndAlso String.IsNullOrEmpty(attribute.NamespaceUri))
                If Not String.IsNullOrEmpty(preview.Value) Then
                    space.RemoveAttribute(preview.LocalName, preview.NamespaceUri)
                    DeleteUnusedPreview(chart, space, preview.Value)
                    changed = True
                End If
                If changed Then space.Save()
            Next

            For Each drawing In drawings
                ClearDrawingChartPreviews(drawing)
            Next
        End Sub

        Private Function RemoveDataCaches(chart As OpenXmlElement) As Boolean
            Dim caches = chart.Descendants().Where(AddressOf IsLinkedChartCache).ToArray()
            For Each cache In caches
                cache.Remove()
            Next
            Return caches.Length > 0
        End Function

        Private Function IsLinkedChartCache(element As OpenXmlElement) As Boolean
            Select Case element.NamespaceUri
                Case ChartNamespace
                    ' Only caches of references are disposable. Literal data is represented separately.
                    Select Case element.LocalName
                        Case "numCache", "strCache", "multiLvlStrCache"
                            Return HasChartFormula(element.Parent, ChartNamespace)
                    End Select
                Case Chart2012Namespace
                    Select Case element.LocalName
                        Case "dlblRangeCache", "dlblFieldTableCache"
                            Return HasChartFormula(element.Parent, Chart2012Namespace)
                    End Select
                Case ChartExNamespace
                    If element.LocalName = "lvl" OrElse element.LocalName = "level" Then
                        Return (element.Parent.LocalName = "numDim" OrElse element.Parent.LocalName = "strDim") AndAlso
                            HasChartFormula(element.Parent, ChartExNamespace)
                    End If
            End Select
            Return False
        End Function

        Private Function HasChartFormula(parent As OpenXmlElement, namespaceUri As String) As Boolean
            Return parent.ChildElements.Any(Function(child) child.NamespaceUri = namespaceUri AndAlso child.LocalName = "f" AndAlso
                                                             Not String.IsNullOrWhiteSpace(child.InnerText))
        End Function

        Private Sub ClearDrawingChartPreviews(drawing As DrawingsPart)
            Dim placement = drawing.WorksheetDrawing
            If placement Is Nothing Then Return
            Dim imageIds As New HashSet(Of String)(StringComparer.Ordinal)
            Dim removedFallback As Boolean
            For Each alternative In placement.Descendants(Of AlternateContent)().ToArray()
                Dim fallback = alternative.GetFirstChild(Of AlternateContentFallback)()
                If fallback Is Nothing OrElse fallback.ChildElements.Count <> 1 Then Continue For
                Dim picture = fallback.FirstChild
                If picture.NamespaceUri <> SpreadsheetDrawingNamespace OrElse picture.LocalName <> "pic" Then Continue For
                Dim chartChoice = alternative.Elements(Of AlternateContentChoice)().Any(
                    Function(choice) choice.ChildElements.Count = 1 AndAlso choice.FirstChild.LocalName = "graphicFrame" AndAlso
                        choice.FirstChild.NamespaceUri = SpreadsheetDrawingNamespace AndAlso choice.Descendants().Any(
                            Function(element) TypeOf element Is ChartXml.ChartReference OrElse
                                (element.NamespaceUri = ChartExNamespace AndAlso element.LocalName = "chart")))
                If Not chartChoice Then Continue For
                imageIds.UnionWith(ImageRelationships(picture))
                fallback.Remove()
                removedFallback = True
            Next
            If Not removedFallback Then Return
            For Each id In imageIds
                DeleteUnusedPreview(drawing, placement, id)
            Next
            placement.Save()
        End Sub

        Private Iterator Function ImageRelationships(root As OpenXmlElement) As IEnumerable(Of String)
            For Each element In root.Descendants()
                For Each attribute In element.GetAttributes()
                    If attribute.NamespaceUri = RelationshipNamespace AndAlso
                       (attribute.LocalName = "embed" OrElse attribute.LocalName = "link") Then
                        Yield attribute.Value
                    End If
                Next
            Next
        End Function

        Private Sub DeleteUnusedPreview(owner As OpenXmlPart, root As OpenXmlElement, id As String)
            If root.Descendants().Prepend(root).Any(Function(element) element.GetAttributes().Any(
                Function(attribute) attribute.NamespaceUri = RelationshipNamespace AndAlso attribute.Value = id)) Then Return
            Dim related As OpenXmlPart = Nothing
            If owner.TryGetPartById(id, related) AndAlso TypeOf related Is ImagePart Then
                owner.DeletePart(id)
            End If
        End Sub
    End Module

End Namespace
