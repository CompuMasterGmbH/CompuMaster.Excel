Imports System.Globalization
Imports System.IO
Imports System.Xml
Imports System.Xml.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Art = DocumentFormat.OpenXml.Drawing
Imports Graphic = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports Chart = DocumentFormat.OpenXml.Drawing.Charts

Namespace ExcelOps

    Partial Public Class OpenXmlExcelDataOperations

        ''' <summary>Lists top-level pictures anchored in a worksheet drawing.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Picture identifiers, names, and alternative text in drawing order.</returns>
        Public Function GetWorksheetPictures(sheetName As String) As IReadOnlyList(Of ExcelWorksheetObjectInfo)
            Using LockWorkbookOperation()
                Dim drawing = GetWorksheetPart(sheetName).DrawingsPart?.WorksheetDrawing
                Dim pictures = DrawingObjects(Of Graphic.Picture)(drawing)
                Return Array.AsReadOnly(pictures.Select(
                    Function(picture) DrawingObjectInfo(picture.NonVisualPictureProperties?.NonVisualDrawingProperties)).Where(Function(info) info IsNot Nothing).ToArray())
            End Using
        End Function

        ''' <summary>Reads the original encoded bytes of an embedded worksheet picture.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="id">Identifier returned by GetWorksheetPictures.</param>
        ''' <returns>The stored media type and a copy of the encoded image.</returns>
        Public Function GetWorksheetPictureData(sheetName As String, id As UInteger) As (ContentType As String, Data As Byte())
            Using LockWorkbookOperation()
                Dim drawing = GetWorksheetPart(sheetName).DrawingsPart
                Dim picture = FindWorksheetPicture(drawing, id)
                Dim relationship = picture.BlipFill?.GetFirstChild(Of Art.Blip)()?.Embed?.Value
                Dim part As OpenXmlPart = Nothing
                If relationship Is Nothing OrElse Not drawing.TryGetPartById(relationship, part) OrElse Not TypeOf part Is ImagePart Then
                    Throw UnsupportedOperation("Reading a worksheet picture without an embedded image")
                End If
                Using input = part.GetStream(FileMode.Open, FileAccess.Read), output As New MemoryStream()
                    input.CopyTo(output)
                    Return (part.ContentType, output.ToArray())
                End Using
            End Using
        End Function

        ''' <summary>Embeds a PNG, JPEG or GIF image as a worksheet picture.</summary>
        ''' <param name="range">Rectangle whose cell edges define the new anchor.</param>
        ''' <param name="data">Encoded image bytes.</param>
        ''' <param name="contentType">Image MIME type.</param>
        ''' <param name="name">Name displayed for the picture in Excel.</param>
        ''' <param name="description">Optional alternative text.</param>
        ''' <returns>The new drawing identifier.</returns>
        Public Function AddWorksheetPicture(range As ExcelRange, data As Byte(), contentType As String,
                                            name As String, Optional description As String = Nothing) As UInteger
            ValidateDrawingRange(range)
            If String.IsNullOrWhiteSpace(name) Then Throw New ArgumentException("Expected a drawing name.", NameOf(name))
            XmlConvert.VerifyXmlChars(name)
            If description IsNot Nothing Then XmlConvert.VerifyXmlChars(description)
            Dim imageType = WorksheetPictureType(data, contentType)
            Dim bytes = DirectCast(data.Clone(), Byte())
            Dim id As UInteger
            EditWorksheetPackage(range.SheetName,
                Sub(part)
                    Dim drawing = GetOrCreateWorksheetDrawing(part)
                    id = NextWorksheetDrawingId(drawing)
                    Dim image = AddDrawingImage(drawing, imageType, bytes)
                    Dim picture As New Graphic.Picture(
                        New Graphic.NonVisualPictureProperties(New Graphic.NonVisualDrawingProperties With {.Id = id, .Name = name, .Description = description},
                            New Graphic.NonVisualPictureDrawingProperties()),
                        New Graphic.BlipFill(New Art.Blip With {.Embed = drawing.GetIdOfPart(image)}, New Art.Stretch(New Art.FillRectangle())),
                        New Graphic.ShapeProperties(New Art.PresetGeometry(New Art.AdjustValueList()) With {.Preset = Art.ShapeTypeValues.Rectangle}))
                    drawing.WorksheetDrawing.AppendChild(CreateWorksheetObjectAnchor(range, picture))
                    drawing.WorksheetDrawing.Save()
                End Sub)
            Return id
        End Function

        ''' <summary>Replaces the encoded bytes of a worksheet picture while retaining its size and position.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="id">Identifier returned by GetWorksheetPictures.</param>
        ''' <param name="data">New encoded image bytes.</param>
        ''' <param name="contentType">PNG, JPEG or GIF MIME type.</param>
        Public Sub ReplaceWorksheetPicture(sheetName As String, id As UInteger, data As Byte(), contentType As String)
            Dim imageType = WorksheetPictureType(data, contentType)
            Dim bytes = DirectCast(data.Clone(), Byte())
            EditWorksheetPackage(sheetName,
                Sub(part)
                    Dim drawing = part.DrawingsPart
                    Dim picture = FindWorksheetPicture(drawing, id)
                    Dim blip = picture.BlipFill?.GetFirstChild(Of Art.Blip)()
                    If String.IsNullOrEmpty(blip?.Embed?.Value) OrElse blip.Link IsNot Nothing Then
                        Throw UnsupportedOperation("Replacing linked or unsupported worksheet pictures")
                    End If
                    Dim original = blip.Embed.Value
                    blip.Embed = drawing.GetIdOfPart(AddDrawingImage(drawing, imageType, bytes))
                    RemoveUnreferencedPicturePart(drawing, original)
                    drawing.WorksheetDrawing.Save()
                End Sub)
        End Sub

        ''' <summary>Moves and resizes a top-level picture to the specified worksheet cell rectangle.</summary>
        ''' <param name="id">Identifier returned by GetWorksheetPictures.</param>
        ''' <param name="range">New rectangle on the picture's current worksheet.</param>
        Public Sub MoveWorksheetPicture(id As UInteger, range As ExcelRange)
            ValidateDrawingRange(range)
            EditWorksheetPackage(range.SheetName,
                Sub(part) ReplaceObjectAnchor(part.DrawingsPart, FindWorksheetPicture(part.DrawingsPart, id), range))
        End Sub

        ''' <summary>Removes a picture and its image relationship when the image is no longer referenced.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="id">Identifier returned by GetWorksheetPictures.</param>
        Public Sub RemoveWorksheetPicture(sheetName As String, id As UInteger)
            EditWorksheetPackage(sheetName,
                Sub(part)
                    Dim drawing = part.DrawingsPart
                    Dim picture = FindWorksheetPicture(drawing, id)
                    Dim original = picture.BlipFill?.GetFirstChild(Of Art.Blip)()?.Embed?.Value
                    picture.Parent.Remove()
                    RemoveUnreferencedPicturePart(drawing, original)
                    drawing.WorksheetDrawing.Save()
                End Sub)
        End Sub

        ''' <summary>Lists the top-level charts anchored in a worksheet, in drawing order.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <returns>Chart identifiers, names, and alternative text.</returns>
        Public Function GetWorksheetChartObjects(sheetName As String) As IReadOnlyList(Of ExcelWorksheetObjectInfo)
            Using LockWorkbookOperation()
                Dim drawing = GetWorksheetPart(sheetName).DrawingsPart?.WorksheetDrawing
                Return Array.AsReadOnly(DrawingObjects(Of Graphic.GraphicFrame)(drawing).Where(AddressOf IsWorksheetChart).
                    Select(Function(frame) DrawingObjectInfo(frame.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties)).
                    Where(Function(info) info IsNot Nothing).ToArray())
            End Using
        End Function

        ''' <summary>Moves and resizes a top-level worksheet chart.</summary>
        ''' <param name="id">Identifier returned by GetWorksheetChartObjects.</param>
        ''' <param name="range">New rectangle on the chart's current worksheet.</param>
        Public Sub MoveWorksheetChart(id As UInteger, range As ExcelRange)
            ValidateDrawingRange(range)
            EditWorksheetPackage(range.SheetName,
                Sub(part) ReplaceObjectAnchor(part.DrawingsPart, FindWorksheetChart(part.DrawingsPart, id), range))
        End Sub

        ''' <summary>Sets the displayed title of an existing classic worksheet chart.</summary>
        ''' <param name="sheetName">Name of the worksheet.</param>
        ''' <param name="id">Identifier returned by GetWorksheetChartObjects.</param>
        ''' <param name="title">Plain title text, or null to remove the title.</param>
        ''' <remarks>Retains the existing title position and its surrounding chart layout.</remarks>
        Public Sub SetWorksheetChartTitle(sheetName As String, id As UInteger, title As String)
            If title IsNot Nothing Then XmlConvert.VerifyXmlChars(title)
            EditWorksheetPackage(sheetName,
                Sub(part)
                    Dim chartPart = FindClassicChartPart(part.DrawingsPart, id)
                    SetClassicChartTitle(chartPart.ChartSpace.GetFirstChild(Of Chart.Chart)(), title)
                    chartPart.ChartSpace.Save()
                End Sub)
        End Sub

        Private Shared Sub SetClassicChartTitle(chart As Chart.Chart, title As String)
            Dim heading = chart.GetFirstChild(Of Chart.Title)()
            If title Is Nothing Then
                heading?.Remove()
                chart.AutoTitleDeleted = New Chart.AutoTitleDeleted With {.Val = True}
                Return
            End If
            If heading Is Nothing Then
                heading = New Chart.Title()
                chart.AddChild(heading)
            End If
            heading.ChartText = New Chart.ChartText(New Chart.RichText(New Art.BodyProperties(), New Art.ListStyle(),
                New Art.Paragraph(New Art.Run(New Art.Text(title)))))
            chart.AutoTitleDeleted = New Chart.AutoTitleDeleted With {.Val = False}
        End Sub

        ''' <summary>Creates a classic chart from worksheet ranges.</summary>
        ''' <param name="anchor">Rectangle whose cell edges define the position and size.</param>
        ''' <param name="name">Name displayed for the drawing in Excel.</param>
        ''' <param name="chartType">Classic chart type to create.</param>
        ''' <param name="series">Linked data series in display order. Pie and doughnut charts use one series.</param>
        ''' <param name="title">Optional chart title.</param>
        ''' <returns>Identifier of the new drawing.</returns>
        Public Function AddWorksheetChart(anchor As ExcelRange, name As String, chartType As ExcelWorksheetChartType,
                                          series As IReadOnlyList(Of ExcelWorksheetChartSeries), Optional title As String = Nothing) As UInteger
            ValidateDrawingRange(anchor)
            If String.IsNullOrWhiteSpace(name) Then Throw New ArgumentException("Expected a drawing name.", NameOf(name))
            XmlConvert.VerifyXmlChars(name)
            If title IsNot Nothing Then XmlConvert.VerifyXmlChars(title)
            If Not [Enum].IsDefined(GetType(ExcelWorksheetChartType), chartType) Then Throw New ArgumentOutOfRangeException(NameOf(chartType))
            Using LockWorkbookOperation()
                Dim chartNamespace = OpenXmlChartModel.ChartNamespace
                Dim circular = chartType = ExcelWorksheetChartType.Pie OrElse chartType = ExcelWorksheetChartType.Doughnut
                Dim elements = LinkedChartSeries(series, chartType = ExcelWorksheetChartType.Line, circular)
                Dim inner As New XElement(chartNamespace + "chart", NewClassicWorksheetChartPlot(chartType, elements),
                    New XElement(chartNamespace + "legend", PivotChartSetting("legendPos", "r")),
                    PivotChartSetting("plotVisOnly", 1), PivotChartSetting("dispBlanksAs", "gap"))
                Dim space As New XElement(chartNamespace + "chartSpace",
                    New XAttribute(XNamespace.Xmlns + "c", chartNamespace.NamespaceName), inner)
                Dim id As UInteger
                EditWorksheetPackage(anchor.SheetName,
                    Sub(part) id = AddChartDrawing(part, anchor, name, space, title))
                Return id
            End Using
        End Function

        ''' <summary>Replaces all data series in a supported classic worksheet chart.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Identifier returned by GetWorksheetChartObjects.</param>
        ''' <param name="series">Replacement series in display order.</param>
        ''' <remarks>Retains the chart layout and axes. The new data series use the chart's default series formatting.</remarks>
        Public Sub SetWorksheetChartSeries(sheetName As String, id As UInteger, series As IReadOnlyList(Of ExcelWorksheetChartSeries))
            Using LockWorkbookOperation()
                EditWorksheetPackage(sheetName,
                    Sub(part)
                        Dim chart = FindClassicChartPart(part.DrawingsPart, id)
                        Dim ns = OpenXmlChartModel.ChartNamespace
                        Dim xml = XElement.Parse(chart.ChartSpace.OuterXml, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                        Dim plots = xml.Element(ns + "chart")?.Element(ns + "plotArea")?.Elements().
                            Where(Function(item) item.Elements(ns + "ser").Any()).ToArray()
                        If xml.Element(ns + "pivotSource") IsNot Nothing OrElse plots Is Nothing OrElse plots.Length <> 1 Then
                            Throw UnsupportedOperation("Replacing series on a PivotChart or chart with multiple plot types")
                        End If
                        Dim plot = plots(0)
                        Dim kind = plot.Name.LocalName
                        If Not {"barChart", "lineChart", "areaChart", "pieChart", "doughnutChart"}.Contains(kind) Then
                            Throw UnsupportedOperation("Replacing series on this classic chart type")
                        End If
                        Dim elements = LinkedChartSeries(series, kind = "lineChart", kind = "pieChart" OrElse kind = "doughnutChart")
                        Dim prior = plot.Elements(ns + "ser").ToArray()
                        prior(0).AddBeforeSelf(elements)
                        prior.Remove()
                        chart.ChartSpace = New Chart.ChartSpace(xml.ToString(SaveOptions.DisableFormatting))
                        chart.ChartSpace.Save()
                    End Sub)
            End Using
        End Sub

        ''' <summary>Removes a top-level classic chart from the worksheet.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Identifier returned by GetWorksheetChartObjects.</param>
        ''' <remarks>Removes the chart relationship when no other drawing references it.</remarks>
        Public Sub RemoveWorksheetChart(sheetName As String, id As UInteger)
            EditWorksheetPackage(sheetName,
                Sub(part)
                    Dim drawing = part.DrawingsPart
                    Dim frame = FindWorksheetChart(drawing, id)
                    Dim chart = FindClassicChartPart(drawing, id)
                    If chart.ChartSpace.GetFirstChild(Of Chart.PivotSource)() IsNot Nothing Then Throw UnsupportedOperation("Removing a linked PivotChart")
                    Dim relationshipId = drawing.GetIdOfPart(chart)
                    frame.Parent.Remove()
                    If Not drawing.WorksheetDrawing.Descendants(Of Chart.ChartReference)().
                           Any(Function(reference) reference.Id?.Value = relationshipId) Then drawing.DeletePart(chart)
                    drawing.WorksheetDrawing.Save()
                End Sub)
        End Sub

        Private Function LinkedChartSeries(series As IReadOnlyList(Of ExcelWorksheetChartSeries), line As Boolean, circular As Boolean) As XElement()
            If series Is Nothing Then Throw New ArgumentNullException(NameOf(series))
            Dim items = series.ToArray()
            If items.Length = 0 OrElse (circular AndAlso items.Length <> 1) OrElse items.Length > 255 Then
                Throw New ArgumentException("Expected a supported number of chart series.", NameOf(series))
            End If
            Dim ns = OpenXmlChartModel.ChartNamespace
            Dim result(items.Length - 1) As XElement
            For index = 0 To items.Length - 1
                Dim item = items(index)
                If item Is Nothing Then Throw New ArgumentException("Expected a chart series.", NameOf(series))
                ValidateChartSeriesRange(item.Values)
                GetWorksheetPart(item.Values.SheetName)
                If item.Name IsNot Nothing Then XmlConvert.VerifyXmlChars(item.Name)
                Dim entry = NewClassicWorksheetChartSeries(index, line, item.Name)
                If item.Categories IsNot Nothing Then
                    ValidateChartSeriesRange(item.Categories)
                    GetWorksheetPart(item.Categories.SheetName)
                    Dim count = Function(range As ExcelRange) range.AddressEnd.RowIndex - range.AddressStart.RowIndex +
                        range.AddressEnd.ColumnIndex - range.AddressStart.ColumnIndex + 1
                    If count(item.Categories) <> count(item.Values) Then
                        Throw New ArgumentException("Expected one category for each value in the series.", NameOf(series))
                    End If
                    Dim category As New XElement(ns + "cat")
                    ResetChartSeriesReference(category, item.Categories, category:=True)
                    entry.Add(category)
                End If
                Dim values As New XElement(ns + "val")
                ResetChartSeriesReference(values, item.Values, category:=False)
                entry.Add(values)
                result(index) = entry
            Next
            Return result
        End Function

        ''' <summary>Changes the worksheet ranges used by an existing classic chart series.</summary>
        ''' <param name="sheetName">Worksheet containing the chart.</param>
        ''' <param name="id">Identifier returned by GetWorksheetChartObjects.</param>
        ''' <param name="seriesIndex">Zero-based index of the series in chart order.</param>
        ''' <param name="values">Range supplying the numeric series values.</param>
        ''' <param name="categories">Optional range supplying the series categories.</param>
        ''' <remarks>Uses a one-dimensional range in the same workbook and clears stale cached points on the edited reference.</remarks>
        Public Sub SetWorksheetChartSeriesRanges(sheetName As String, id As UInteger, seriesIndex As Integer, values As ExcelRange,
                                                 Optional categories As ExcelRange = Nothing)
            If seriesIndex < 0 Then Throw New ArgumentOutOfRangeException(NameOf(seriesIndex))
            ValidateChartSeriesRange(values)
            If categories IsNot Nothing Then ValidateChartSeriesRange(categories)
            Using LockWorkbookOperation()
                GetWorksheetPart(values.SheetName)
                If categories IsNot Nothing Then GetWorksheetPart(categories.SheetName)
                EditWorksheetPackage(sheetName,
                    Sub(part)
                        Dim chart = FindClassicChartPart(part.DrawingsPart, id)
                        Dim chartNamespace = OpenXmlChartModel.ChartNamespace
                        Dim xml = XElement.Parse(chart.ChartSpace.OuterXml, System.Xml.Linq.LoadOptions.PreserveWhitespace)
                        Dim series = xml.Descendants(chartNamespace + "ser").ElementAtOrDefault(seriesIndex)
                        If series Is Nothing Then Throw New ArgumentOutOfRangeException(NameOf(seriesIndex))
                        Dim valueRole = If(series.Element(chartNamespace + "val"), series.Element(chartNamespace + "yVal"))
                        ResetChartSeriesReference(valueRole, values, category:=False)
                        If categories IsNot Nothing Then
                            Dim categoryRole = If(series.Element(chartNamespace + "cat"), series.Element(chartNamespace + "xVal"))
                            ResetChartSeriesReference(categoryRole, categories, category:=categoryRole?.Name.LocalName = "cat")
                        End If
                        chart.ChartSpace = New Chart.ChartSpace(xml.ToString(SaveOptions.DisableFormatting))
                        chart.ChartSpace.Save()
                    End Sub)
            End Using
        End Sub

        Private Shared Sub ResetChartSeriesReference(role As XElement, range As ExcelRange, category As Boolean)
            If role Is Nothing Then Throw New NotSupportedException("The selected chart series does not support that range.")
            Dim chartNamespace = OpenXmlChartModel.ChartNamespace
            Dim existing = role.Elements().SingleOrDefault()
            Dim useText = category AndAlso existing?.Name.LocalName <> "numRef" AndAlso existing?.Name.LocalName <> "numLit"
            If existing?.Name.LocalName = "multiLvlStrRef" Then Throw New NotSupportedException("Editing multilevel series categories is not supported.")
            role.ReplaceNodes(New XElement(chartNamespace + If(useText, "strRef", "numRef"),
                New XElement(chartNamespace + "f", QualifiedRangeAddress(range))))
        End Sub

        Private Shared Function QualifiedRangeAddress(range As ExcelRange) As String
            Dim first = AbsoluteCellAddress(range.AddressStart)
            Dim last = AbsoluteCellAddress(range.AddressEnd)
            Return FormatSheetName(range.SheetName) & If(first = last, first, first & ":" & last)
        End Function

        Private Shared Function AbsoluteCellAddress(cell As ExcelCell) As String
            Dim address = ExcelCell.LocalCellAddress(cell.RowIndex, cell.ColumnIndex)
            Dim digits = address.Length - (cell.RowIndex + 1).ToString(CultureInfo.InvariantCulture).Length
            Return "$" & address.Substring(0, digits) & "$" & address.Substring(digits)
        End Function

        Private Shared Sub ValidateChartSeriesRange(range As ExcelRange)
            ValidateFormattingRange(range)
            If range.AddressStart.RowIndex <> range.AddressEnd.RowIndex AndAlso range.AddressStart.ColumnIndex <> range.AddressEnd.ColumnIndex Then
                Throw New ArgumentException("Expected a one-dimensional range for a chart series.", NameOf(range))
            End If
        End Sub

        Private Sub EditWorksheetPackage(sheetName As String, edit As Action(Of WorksheetPart))
            Using LockWorkbookOperation()
                Dim id = WorkbookPart.GetIdOfPart(GetWorksheetPart(sheetName))
                Using changes As New StagedWorkbookChanges()
                    changes.Add(Me,
                        Sub(book)
                            Dim worksheet = DirectCast(book.GetPartById(id), WorksheetPart)
                            edit(worksheet)
                            SaveWorksheet(worksheet.Worksheet, worksheet)
                        End Sub, resetFormulaResults:=False)
                    changes.Apply()
                End Using
            End Using
        End Sub

        Private Shared Function DrawingObjects(Of T As OpenXmlElement)(drawing As Graphic.WorksheetDrawing) As IEnumerable(Of T)
            If drawing Is Nothing Then Return Enumerable.Empty(Of T)()
            Return drawing.ChildElements.OfType(Of OpenXmlCompositeElement)().SelectMany(Function(anchor) anchor.Elements(Of T)())
        End Function

        Private Shared Function DrawingObjectInfo(properties As Graphic.NonVisualDrawingProperties) As ExcelWorksheetObjectInfo
            If properties?.Id Is Nothing Then Return Nothing
            Return New ExcelWorksheetObjectInfo(properties.Id.Value, properties.Name?.Value, properties.Description?.Value)
        End Function

        Private Shared Function FindWorksheetPicture(drawing As DrawingsPart, id As UInteger) As Graphic.Picture
            Dim picture = DrawingObjects(Of Graphic.Picture)(drawing?.WorksheetDrawing).SingleOrDefault(
                Function(item) If(item.NonVisualPictureProperties?.NonVisualDrawingProperties?.Id?.Value, 0UI) = id)
            If picture Is Nothing Then Throw New ArgumentException("The worksheet has no top-level picture with that identifier.", NameOf(id))
            Return picture
        End Function

        Private Shared Function IsWorksheetChart(frame As Graphic.GraphicFrame) As Boolean
            Dim data = frame.Graphic?.GraphicData
            Return data IsNot Nothing AndAlso (data.GetFirstChild(Of Chart.ChartReference)() IsNot Nothing OrElse
                data.ChildElements.Any(Function(child) child.NamespaceUri = OpenXmlExtendedChart.ChartExNamespace.NamespaceName AndAlso child.LocalName = "chart"))
        End Function

        Private Shared Function FindWorksheetChart(drawing As DrawingsPart, id As UInteger) As Graphic.GraphicFrame
            Dim frame = DrawingObjects(Of Graphic.GraphicFrame)(drawing?.WorksheetDrawing).SingleOrDefault(
                Function(item) If(item.NonVisualGraphicFrameProperties?.NonVisualDrawingProperties?.Id?.Value, 0UI) = id AndAlso IsWorksheetChart(item))
            If frame Is Nothing Then Throw New ArgumentException("The worksheet has no top-level chart with that identifier.", NameOf(id))
            Return frame
        End Function

        Private Shared Function FindClassicChartPart(drawing As DrawingsPart, id As UInteger) As ChartPart
            Dim frame = FindWorksheetChart(drawing, id)
            Dim reference = frame.Graphic.GraphicData.GetFirstChild(Of Chart.ChartReference)()
            Dim part As OpenXmlPart = Nothing
            If reference?.Id Is Nothing OrElse Not drawing.TryGetPartById(reference.Id.Value, part) OrElse Not TypeOf part Is ChartPart Then
                Throw New NotSupportedException("This operation requires an existing classic chart.")
            End If
            Return DirectCast(part, ChartPart)
        End Function

        Private Shared Function WorksheetPictureType(data As Byte(), contentType As String) As PartTypeInfo
            If data Is Nothing Then Throw New ArgumentNullException(NameOf(data))
            Select Case contentType
                Case "image/png"
                    If data.Length >= 8 AndAlso data.Take(8).SequenceEqual(New Byte() {137, 80, 78, 71, 13, 10, 26, 10}) Then Return ImagePartType.Png
                Case "image/jpeg"
                    If data.Length >= 3 AndAlso data(0) = &HFF AndAlso data(1) = &HD8 AndAlso data(2) = &HFF Then Return ImagePartType.Jpeg
                Case "image/gif"
                    If data.Length >= 6 AndAlso System.Text.Encoding.ASCII.GetString(data, 0, 6).StartsWith("GIF8", StringComparison.Ordinal) Then Return ImagePartType.Gif
            End Select
            Throw New ArgumentException("Expected a PNG, JPEG or GIF matching the MIME type.", NameOf(data))
        End Function

        Private Shared Function AddDrawingImage(drawing As DrawingsPart, imageType As PartTypeInfo, data As Byte()) As ImagePart
            Dim image = drawing.AddImagePart(imageType)
            Using input As New MemoryStream(data, writable:=False)
                image.FeedData(input)
            End Using
            Return image
        End Function

        Private Shared Sub RemoveUnreferencedPicturePart(drawing As DrawingsPart, id As String)
            If id IsNot Nothing AndAlso Not drawing.WorksheetDrawing.Descendants(Of Art.Blip)().Any(
                Function(blip) String.Equals(blip.Embed?.Value, id, StringComparison.Ordinal)) Then
                drawing.DeletePart(id)
            End If
        End Sub

        Private Shared Sub ValidateDrawingRange(range As ExcelRange)
            ValidateFormattingRange(range)
            ValidateCoordinates(range.AddressEnd.RowIndex + 1, range.AddressEnd.ColumnIndex + 1)
        End Sub

        Private Shared Function GetOrCreateWorksheetDrawing(worksheet As WorksheetPart) As DrawingsPart
            Dim drawing = worksheet.DrawingsPart
            If drawing Is Nothing Then
                drawing = worksheet.AddNewPart(Of DrawingsPart)()
                drawing.WorksheetDrawing = New Graphic.WorksheetDrawing()
                worksheet.Worksheet.AddChild(New Drawing With {.Id = worksheet.GetIdOfPart(drawing)})
            End If
            Return drawing
        End Function

        Private Shared Function NextWorksheetDrawingId(drawing As DrawingsPart) As UInteger
            Return drawing.WorksheetDrawing.Descendants(Of Graphic.NonVisualDrawingProperties)().
                Select(Function(item) If(item.Id?.Value, 0UI)).DefaultIfEmpty().Max() + 1UI
        End Function

        Private Shared Function CreateWorksheetObjectAnchor(range As ExcelRange, subject As OpenXmlElement) As Graphic.TwoCellAnchor
            Dim first = range.AddressStart
            Dim last = range.AddressEnd
            Return New Graphic.TwoCellAnchor(
                New Graphic.FromMarker(New Graphic.ColumnId(first.ColumnIndex.ToString(CultureInfo.InvariantCulture)), New Graphic.ColumnOffset("0"),
                    New Graphic.RowId(first.RowIndex.ToString(CultureInfo.InvariantCulture)), New Graphic.RowOffset("0")),
                New Graphic.ToMarker(New Graphic.ColumnId((last.ColumnIndex + 1).ToString(CultureInfo.InvariantCulture)), New Graphic.ColumnOffset("0"),
                    New Graphic.RowId((last.RowIndex + 1).ToString(CultureInfo.InvariantCulture)), New Graphic.RowOffset("0")),
                subject, New Graphic.ClientData())
        End Function

        Private Shared Sub ReplaceObjectAnchor(drawing As DrawingsPart, subject As OpenXmlElement, range As ExcelRange)
            Dim previous = subject.Parent
            drawing.WorksheetDrawing.ReplaceChild(CreateWorksheetObjectAnchor(range, subject.CloneNode(True)), previous)
            drawing.WorksheetDrawing.Save()
        End Sub

    End Class

End Namespace
