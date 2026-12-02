Imports System.Globalization
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Art = DocumentFormat.OpenXml.Drawing
Imports Graphic = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports OfficeSlicer = DocumentFormat.OpenXml.Office2010.Drawing.Slicer
Imports X14 = DocumentFormat.OpenXml.Office2010.Excel

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        Private Const SlicerWorkbookExtensionUri As String = "{BBE1A952-AA13-448e-AADC-164F8A28A991}"
        Private Const SlicerWorksheetExtensionUri As String = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"
        Private Const SlicerPivotCacheExtensionUri As String = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}"

        ''' <summary>Creates a worksheet slicer connected to a local classic PivotTable.</summary>
        ''' <param name="reportSheetName">Name of the worksheet containing the PivotTable.</param>
        ''' <param name="pivotTableName">Name of the connected PivotTable.</param>
        ''' <param name="sourceField">Existing row, column, or report filter field.</param>
        ''' <param name="anchor">Rectangle on the worksheet that will contain the slicer.</param>
        ''' <param name="name">Unique workbook name for the control cache and view.</param>
        ''' <param name="caption">Visible caption, or null to display the source field name.</param>
        ''' <remarks>Preserves the current report filter selection and uses the workbook's default slicer style.</remarks>
        Public Sub AddPivotSlicer(reportSheetName As String, pivotTableName As String, sourceField As String,
                                  anchor As ExcelRange, name As String, Optional caption As String = Nothing)
            ValidateDrawingRange(anchor)
            ValidateEditableDefinedName(name)
            If caption IsNot Nothing Then XmlConvert.VerifyXmlChars(caption)
            Using LockWorkbookOperation()
                Dim worksheet = GetWorksheetPart(reportSheetName)
                Dim target = GetWorksheetPart(anchor.SheetName)
                If If(target.Worksheet.GetFirstChild(Of SheetProtection)()?.Sheet?.Value, False) Then
                    Throw UnsupportedOperation("Adding a slicer to a protected worksheet")
                End If
                If WorkbookPart.Workbook.DefinedNames?.Elements(Of DefinedName)().
                    Any(Function(item) String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase)) = True OrElse
                    ReadPivotControls().Any(Function(item) String.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase)) OrElse
                    WorkbookPart.WorksheetParts.SelectMany(Function(item) item.SlicersParts).
                    SelectMany(Function(item) item.Slicers.Elements(Of X14.Slicer)()).
                    Any(Function(item) String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase)) Then
                    Throw New ArgumentException("The workbook already uses this slicer name.", NameOf(name))
                End If
                Dim pivot = RequireWorksheetPivot(worksheet, pivotTableName)
                Dim layout = ReadEditablePivotLayout(reportSheetName, pivot)
                Dim cache = pivot.PivotTableCacheDefinitionPart.PivotCacheDefinition
                Dim cacheFields = cache.CacheFields.Elements(Of CacheField)().ToArray()
                Dim fieldNames = cacheFields.Select(Function(field) DecodeText(field.Name.Value)).ToArray()
                Dim fieldIndex = PivotFieldIndex(fieldNames, sourceField)
                Dim fieldName = fieldNames(fieldIndex)
                If layout.CalculatedItems.Any(Function(item) String.Equals(item.Field, fieldName, StringComparison.OrdinalIgnoreCase)) Then
                    Throw UnsupportedOperation("Adding a slicer on the same axis field as a calculated item")
                End If
                Dim selection = layout.ReportFilters.Concat(layout.AxisFilters).FirstOrDefault(
                    Function(filter) String.Equals(filter.Field, fieldName, StringComparison.OrdinalIgnoreCase))
                Dim pivotField = pivot.PivotTableDefinition.PivotFields.Elements(Of PivotField)().ElementAt(fieldIndex)
                Dim cacheItems = PivotFilterItems(cacheFields(fieldIndex))
                If pivotField.Axis Is Nothing OrElse cacheFields(fieldIndex).GetFirstChild(Of FieldGroup)() IsNot Nothing OrElse
                    cacheItems Is Nothing OrElse Not cacheItems.HasChildren Then
                    Throw UnsupportedOperation("Adding a slicer without an ungrouped axis or report-filter field")
                End If
                Dim pivotItems = pivotField.GetFirstChild(Of Items)()
                Dim sortOrder = If(pivotItems?.ChildElements.Select(Function(item) PivotAttributeValue(item, "x")).
                    Where(Function(index) index IsNot Nothing).Select(Function(index) Integer.Parse(index, CultureInfo.InvariantCulture)),
                    Enumerable.Empty(Of Integer)())
                Dim indexes = sortOrder.Concat(Enumerable.Range(0, cacheItems.ChildElements.Count)).Distinct().ToArray()
                Dim selected As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                If selection IsNot Nothing Then
                    For Each value In selection.SelectedValues
                        selected.Add(PivotValueKind(value) & PivotValueText(value))
                    Next
                End If
                Dim items = indexes.Select(
                    Function(index)
                        Dim value = ReadPivotCacheItem(cacheItems, index.ToString(CultureInfo.InvariantCulture))
                        Return New XElement(PivotSlicerNamespace + "i", New XAttribute("x", index),
                            If(selected.Count = 0 OrElse selected.Contains(PivotValueKind(value) & PivotValueText(value)), New XAttribute("s", 1), Nothing))
                    End Function).ToArray()

                Dim reportId = WorkbookPart.GetIdOfPart(worksheet)
                Dim targetId = WorkbookPart.GetIdOfPart(target)
                Dim pivotId = worksheet.GetIdOfPart(pivot)
                Dim sheetId = WorkbookSheets().Single(Function(sheet) sheet.Id.Value = reportId).SheetId.Value
                Dim reportName = pivot.PivotTableDefinition.Name.Value
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim report = DirectCast(book.GetPartById(reportId), WorksheetPart)
                            Dim pivotCache = DirectCast(report.GetPartById(pivotId), PivotTablePart).PivotTableCacheDefinitionPart.PivotCacheDefinition
                            Dim compatibilityId = EnsureSlicerPivotCacheId(book, pivotCache)
                            WriteNewSlicerCache(book, name, fieldName, sheetId, reportName, compatibilityId, items)
                            Dim viewSheet = DirectCast(book.GetPartById(targetId), WorksheetPart)
                            WriteSlicerView(viewSheet, name, If(caption, fieldName))
                            AddSlicerDrawing(viewSheet, anchor, name)
                            SaveWorksheet(viewSheet.Worksheet, viewSheet)
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
            End Using
        End Sub

        Private Shared Function EnsureSlicerPivotCacheId(book As WorkbookPart, cache As PivotCacheDefinition,
                                                         Optional replaceExisting As Boolean = False) As UInteger
            Dim existing As UInteger
            If Not replaceExisting AndAlso UInteger.TryParse(PivotCompatibilityCacheId(cache), NumberStyles.None,
                CultureInfo.InvariantCulture, existing) Then Return existing
            Dim used = book.PivotTableCacheDefinitionParts.Select(Function(part) PivotCompatibilityCacheId(part.PivotCacheDefinition)).
                Where(Function(id) id IsNot Nothing).ToHashSet(StringComparer.Ordinal)
            Dim nextId = 1UI
            While used.Contains(nextId.ToString(CultureInfo.InvariantCulture))
                nextId += 1UI
            End While
            Dim extensions = cache.GetFirstChild(Of PivotCacheDefinitionExtensionList)()
            If extensions Is Nothing Then
                extensions = New PivotCacheDefinitionExtensionList()
                cache.AddChild(extensions)
            End If
            Dim extension = extensions.Elements(Of PivotCacheDefinitionExtension)().
                FirstOrDefault(Function(item) String.Equals(item.Uri?.Value, SlicerPivotCacheExtensionUri, StringComparison.OrdinalIgnoreCase))
            If extension Is Nothing Then
                extension = New PivotCacheDefinitionExtension With {.Uri = SlicerPivotCacheExtensionUri}
                extensions.AppendChild(extension)
            End If
            Dim definition = extension.GetFirstChild(Of X14.PivotCacheDefinition)()
            If definition Is Nothing Then
                definition = New X14.PivotCacheDefinition()
                extension.AppendChild(definition)
            End If
            definition.PivotCacheId = nextId
            cache.Save()
            Return nextId
        End Function

        Private Shared Sub WriteNewSlicerCache(book As WorkbookPart, name As String, sourceField As String,
                                               sheetId As UInteger, pivotName As String, compatibilityId As UInteger, items As XElement())
            Dim ns = PivotSlicerNamespace
            Dim root As New XElement(ns + "slicerCacheDefinition", New XAttribute("name", name), New XAttribute("sourceName", sourceField),
                New XElement(ns + "pivotTables", New XElement(ns + "pivotTable", New XAttribute("tabId", sheetId), New XAttribute("name", pivotName))),
                New XElement(ns + "data", New XElement(ns + "tabular", New XAttribute("pivotCacheId", compatibilityId),
                    New XElement(ns + "items", New XAttribute("count", items.Length), items))))
            Dim part = book.AddNewPart(Of SlicerCachePart)()
            part.SlicerCacheDefinition = New X14.SlicerCacheDefinition(root.ToString(SaveOptions.DisableFormatting))
            part.SlicerCacheDefinition.Save()
            RegisterSlicerCache(book, part, name)
        End Sub

        Private Shared Sub RegisterSlicerCache(book As WorkbookPart, part As SlicerCachePart, name As String)
            Dim workbook = book.Workbook
            Dim extensions = workbook.GetFirstChild(Of WorkbookExtensionList)()
            If extensions Is Nothing Then
                extensions = New WorkbookExtensionList()
                workbook.AddChild(extensions)
            End If
            Dim extension = extensions.Elements(Of WorkbookExtension)().
                FirstOrDefault(Function(item) String.Equals(item.Uri?.Value, SlicerWorkbookExtensionUri, StringComparison.OrdinalIgnoreCase))
            If extension Is Nothing Then
                extension = New WorkbookExtension With {.Uri = SlicerWorkbookExtensionUri}
                extensions.AppendChild(extension)
            End If
            Dim list = extension.GetFirstChild(Of X14.SlicerCaches)()
            If list Is Nothing Then list = extension.AppendChild(New X14.SlicerCaches())
            list.AppendChild(New X14.SlicerCache With {.Id = book.GetIdOfPart(part)})
            If workbook.DefinedNames Is Nothing Then workbook.AddChild(New DefinedNames())
            Dim existing = workbook.DefinedNames.Elements(Of DefinedName)().FirstOrDefault(
                Function(item) item.LocalSheetId Is Nothing AndAlso String.Equals(item.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
            If existing Is Nothing Then
                workbook.DefinedNames.AppendChild(New DefinedName("#N/A") With {.Name = name})
            ElseIf existing.Text <> "#N/A" Then
                Throw New ArgumentException("The slicer cache name conflicts with a workbook defined name.", NameOf(name))
            End If
        End Sub

        Private Shared Sub WriteSlicerView(sheet As WorksheetPart, name As String, caption As String)
            Dim part = sheet.SlicersParts.SingleOrDefault()
            If part Is Nothing Then
                part = sheet.AddNewPart(Of SlicersPart)()
                part.Slicers = New X14.Slicers()
                Dim extensions = sheet.Worksheet.GetFirstChild(Of WorksheetExtensionList)()
                If extensions Is Nothing Then
                    extensions = New WorksheetExtensionList()
                    sheet.Worksheet.AddChild(extensions)
                End If
                extensions.AppendChild(New WorksheetExtension(
                    New X14.SlicerList(New X14.SlicerRef With {.Id = sheet.GetIdOfPart(part)})) With {.Uri = SlicerWorksheetExtensionUri})
            End If
            part.Slicers.AppendChild(New X14.Slicer With {.Name = name, .Cache = name, .Caption = caption, .RowHeight = 257175UI})
            part.Slicers.Save()
        End Sub

        Private Shared Sub AddSlicerDrawing(sheet As WorksheetPart, anchor As ExcelRange, name As String)
            Dim drawing = sheet.DrawingsPart
            If drawing Is Nothing Then
                drawing = sheet.AddNewPart(Of DrawingsPart)()
                drawing.WorksheetDrawing = New Graphic.WorksheetDrawing()
                sheet.Worksheet.AddChild(New Drawing With {.Id = sheet.GetIdOfPart(drawing)})
            End If
            Dim id = drawing.WorksheetDrawing.Descendants(Of Graphic.NonVisualDrawingProperties)().
                Select(Function(item) If(item.Id?.Value, 0UI)).DefaultIfEmpty().Max() + 1UI
            Dim frame As New Graphic.GraphicFrame(
                New Graphic.NonVisualGraphicFrameProperties(New Graphic.NonVisualDrawingProperties With {.Id = id, .Name = name},
                    New Graphic.NonVisualGraphicFrameDrawingProperties()),
                New Graphic.Transform(New Art.Offset With {.X = 0L, .Y = 0L}, New Art.Extents With {.Cx = 0L, .Cy = 0L}),
                New Art.Graphic(New Art.GraphicData(New OfficeSlicer.Slicer With {.Name = name}) With {
                    .Uri = SlicerDrawingNamespace}))
            Dim choice As New AlternateContentChoice With {.Requires = "a14"}
            choice.AddNamespaceDeclaration("a14", "http://schemas.microsoft.com/office/drawing/2010/main")
            choice.AppendChild(frame)
            Dim fallback As New Graphic.Shape(
                New Graphic.NonVisualShapeProperties(New Graphic.NonVisualDrawingProperties With {.Id = 0UI, .Name = String.Empty},
                    New Graphic.NonVisualShapeDrawingProperties()),
                New Graphic.ShapeProperties(New Art.PresetGeometry(New Art.AdjustValueList()) With {.Preset = Art.ShapeTypeValues.Rectangle}))
            Dim alternative As New AlternateContent()
            alternative.Append(choice, New AlternateContentFallback(fallback))
            Dim placement = CreateWorksheetObjectAnchor(anchor, alternative)
            placement.EditAs = Graphic.EditAsValues.OneCell
            drawing.WorksheetDrawing.AppendChild(placement)
            drawing.WorksheetDrawing.Save()
        End Sub

    End Class

End Namespace