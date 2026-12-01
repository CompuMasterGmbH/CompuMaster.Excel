Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    Private Const HtmlPictureBase64 As String = "iVBORw0KGgoAAAANSUhEUgAAAAQAAAADCAIAAAA7ljmRAAAAGElEQVR4nGNQjLrzdZ83hGSAs4AkA7IMAIO0E/9CquGAAAAAAElFTkSuQmCC"
    Private Const HtmlPictureUri As String = "data:image/png;base64," & HtmlPictureBase64
    Private Const HtmlSvgUri As String = "data:image/svg+xml;base64,"
    Private Shared ReadOnly HtmlDrawingNs As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    Private Shared ReadOnly HtmlArtNs As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main"
    Private Shared ReadOnly HtmlRelationshipNs As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    <TestCase("clustered")>
    <TestCase("line")>
    <TestCase("pie")>
    Public Sub OpenXmlHtmlMedia_PicturesAndChartsHaveIndependentModes(group As String)
        Using workbook = CreateHtmlMediaWorkbook(group)
            Dim options As New HtmlWorkbookExportOptions()
            Dim grid = workbook.ExportWorkbookToHtml(options).ToString()
            Assert.That(grid, Does.Contain("Visible grid").And.Not.Contain("<img"))
            options.PictureOutputMode = HtmlPictureOutputMode.Omit
            options.ChartOutputMode = HtmlChartOutputMode.Omit
            Assert.That(workbook.ExportWorkbookToHtml(options).ToString(), [Is].EqualTo(grid))

            options.PictureOutputMode = HtmlPictureOutputMode.Embed
            Dim pictures = workbook.ExportWorkbookToHtml(options).ToString()
            Assert.That(pictures, Does.Contain(HtmlPictureUri).And.Not.Contain(HtmlSvgUri))
            Assert.That(AssetUrls(pictures), Has.Length.EqualTo(2))
            options.ExportHiddenSheets = True
            Assert.That(AssetUrls(workbook.ExportWorkbookToHtml(options).ToString()), Has.Length.EqualTo(3))
            options.ExportHiddenSheets = False

            options.PictureOutputMode = HtmlPictureOutputMode.EngineDefault
            options.ChartOutputMode = HtmlChartOutputMode.Embed
            Assert.That(workbook.ExportWorkbookToHtml(options).ToString(), Does.Contain(HtmlSvgUri).And.Not.Contain(HtmlPictureUri))
            options.ExportChartSheets = True
            options.ChartOutputMode = HtmlChartOutputMode.Omit
            options.ExportWorkSheets = False
            Assert.That(AssetUrls(workbook.ExportWorkbookToHtml(options).ToString()), Has.Length.EqualTo(1))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlHtmlMedia_PreservesStackingCropAltAndRangeIntersection()
        Using workbook = CreateHtmlMediaWorkbook("clustered")
            Dim options As New HtmlSheetExportOptions With {
                .PictureOutputMode = HtmlPictureOutputMode.Embed, .ChartOutputMode = HtmlChartOutputMode.Embed,
                .FirstColumnIndex = 1, .LastColumnIndex = 3, .LastRowIndex = 6}
            Dim table = workbook.ExportSheetToHtml("Data", options, HtmlDocumentExportParts.TableOnly).ToString()
            Assert.That(table, Does.StartWith("<div class=""xlChartGrid"""))
            Assert.That(table, Does.Contain("clip-path:inset(").And.Contain("overflow:hidden").And.Contain("transform:rotate(15deg)"))
            Dim sources = AssetUrls(table)
            Assert.That(sources, Has.Length.EqualTo(3))
            Assert.That(sources(0), [Is].EqualTo(HtmlPictureUri))
            Assert.That(sources(1), Does.StartWith(HtmlSvgUri))
            Assert.That(sources(2), [Is].EqualTo(HtmlPictureUri))
            Assert.That(table, Does.Contain("alt=""Front &lt;image&gt; &amp; text""").And.Not.Contain("https://"))
            Dim section = workbook.ExportSheetToHtml("Data", options, HtmlDocumentExportParts.ContentOnly).ToString()
            Assert.That(section, Does.Contain(table).And.Not.Contain("<html>"))

            Dim visual = TestEnvironment.FullPathOfDynTestFile(workbook, "OpenXmlHtmlMedia-Stacking.html")
            workbook.ExportSheetToHtml("Data", visual, options)
            Assert.That(File.ReadAllText(visual), Does.Contain(table))
            HtmlVisualReview.OpenIfRequested(visual, openByDefault:=False)

            options.FirstColumnIndex = 15
            options.LastColumnIndex = Nothing
            Assert.That(AssetUrls(workbook.ExportSheetToHtml("Data", options).ToString()), [Is].Empty)
        End Using
    End Sub

    <Test>
    Public Async Function OpenXmlHtmlMedia_WritesFilesAndPublishesOneInMemoryBatch() As Task
        Using workbook = CreateHtmlMediaWorkbook("line")
            Dim options As New HtmlWorkbookExportOptions With {
                .PictureOutputMode = HtmlPictureOutputMode.Files, .ChartOutputMode = HtmlChartOutputMode.Embed,
                .ExportChartSheets = True, .ChartSheetOutputMode = HtmlChartOutputMode.Files}
            Assert.Throws(Of ArgumentException)(Sub() workbook.ExportWorkbookToHtml(options))
            Dim batches As New List(Of IReadOnlyDictionary(Of String, Byte()))()
            options.AssetSink = Sub(batch) batches.Add(batch)

            Dim html = workbook.ExportWorkbookToHtml(options).ToString()
            Dim linked = AssetUrls(html).Where(Function(url) Not url.StartsWith("data:", StringComparison.Ordinal)).ToArray()
            Assert.That(batches, Has.Count.EqualTo(1))
            Assert.That(linked, Has.Length.EqualTo(3))
            Assert.That(batches(0).Keys, [Is].EquivalentTo(linked))
            Assert.That(batches(0)(linked(0)), [Is].EqualTo(Convert.FromBase64String(HtmlPictureBase64)))

            Dim target = Path.Combine(_directory, "mixed.html")
            workbook.ExportWorkbookToHtml(target, options)
            Dim sources = AssertFileAssets(target)
            Await workbook.ExportWorkbookToHtmlFileAsync(target, options)
            Dim newer = AssertFileAssets(target)
            Assert.That(newer.Select(Function(bytes) Convert.ToBase64String(bytes)), [Is].EquivalentTo(sources.Select(Function(bytes) Convert.ToBase64String(bytes))))
            Assert.That(batches, Has.Count.EqualTo(1))

            Dim sheetOutput = Path.Combine(_directory, "individual.html")
            Await workbook.ExportSheetToHtmlFileAsync("Data", sheetOutput, options, HtmlDocumentExportParts.ContentOnly)
            Assert.That(AssertFileAssets(sheetOutput), Has.Length.EqualTo(2))
        End Using
    End Function

    <Test>
    Public Sub OpenXmlHtmlMedia_MediaLimitsApplyAtExactBoundaries()
        Using workbook = CreateHtmlMediaWorkbook(Nothing, pictureSize:=4)
            Dim bytes = Convert.FromBase64String(HtmlPictureBase64).Length
            Dim options As New HtmlSheetExportOptions With {.PictureOutputMode = HtmlPictureOutputMode.Embed}
            Dim optionsExact = New HtmlExportResourceLimits(maxGraphics:=2, maxAssetBytes:=bytes, maxTotalAssetBytes:=2L * bytes,
                maxImageDimension:=4, maxImagePixels:=16, maxInlineCharacters:=2L * HtmlPictureUri.Length)
            options.ResourceLimits = optionsExact
            Dim html = workbook.ExportSheetToHtml("Data", options).ToString()
            Assert.That(AssetUrls(html), Has.Length.EqualTo(2))
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxGraphics:=1), NameOf(optionsExact.MaxGraphics), 2)
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxAssetBytes:=bytes - 1), NameOf(optionsExact.MaxAssetBytes), bytes)
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxTotalAssetBytes:=2L * bytes - 1), NameOf(optionsExact.MaxTotalAssetBytes), bytes * 2)
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxImageDimension:=3), NameOf(optionsExact.MaxImageDimension), 4)
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxImagePixels:=15), NameOf(optionsExact.MaxImagePixels), 16)
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxInlineCharacters:=2L * HtmlPictureUri.Length - 1),
                        NameOf(optionsExact.MaxInlineCharacters), 2L * HtmlPictureUri.Length)
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxTotalOutputCharacters:=html.Length - 1),
                        NameOf(optionsExact.MaxTotalOutputCharacters), html.Length)
            Dim markupLength = html.Length - 2 * HtmlPictureUri.Length
            options.ResourceLimits = New HtmlExportResourceLimits(maxOutputCharacters:=markupLength, maxTotalOutputCharacters:=html.Length)
            Assert.That(workbook.ExportSheetToHtml("Data", options).ToString(), [Is].EqualTo(html))
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxOutputCharacters:=markupLength - 1),
                        NameOf(optionsExact.MaxOutputCharacters), markupLength)
        End Using
    End Sub

    <TestCase("oneCellAnchor")>
    <TestCase("twoCellAnchor")>
    <TestCase("absoluteAnchor")>
    Public Sub OpenXmlHtmlMedia_PictureAnchorKindsUseTheSameWorksheetViewport(anchorKind As String)
        Using workbook = CreateHtmlMediaWorkbook(Nothing, pictureSize:=4, anchorKind:=anchorKind)
            Dim options As New HtmlSheetExportOptions With {.PictureOutputMode = HtmlPictureOutputMode.Embed, .FirstRowIndex = 1}
            Dim markup = workbook.ExportSheetToHtml("Data", options, HtmlDocumentExportParts.TableOnly).ToString()
            Assert.That(markup, Does.Contain("alt=""Behind the chart"" style=""position:absolute;left:48px;top:10px;width:4px;height:4px"""))
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlHtmlMedia_ChecksDecodedDimensionsBeforeWritingAnAsset()
        Using workbook = CreateHtmlMediaWorkbook(Nothing, pictureSize:=2)
            Dim options As New HtmlSheetExportOptions With {
                .PictureOutputMode = HtmlPictureOutputMode.Embed,
                .ResourceLimits = New HtmlExportResourceLimits(maxImageDimension:=4, maxImagePixels:=12)}
            Assert.That(AssetUrls(workbook.ExportSheetToHtml("Data", options).ToString()), Has.Length.EqualTo(2))
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxImageDimension:=3),
                        NameOf(HtmlExportResourceLimits.MaxImageDimension), 4)
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxImagePixels:=11),
                        NameOf(HtmlExportResourceLimits.MaxImagePixels), 12)
        End Using
    End Sub

    <TestCase("png", "png")>
    <TestCase("jpeg", "jpeg")>
    <TestCase("webp", "webp")>
    Public Sub OpenXmlHtmlMedia_RasterizerUsesTheSameLimitsAndFileAllowlist(format As String, mimeSubtype As String)
        Using workbook = CreateHtmlMediaWorkbook("pie")
            Dim options As New HtmlSheetExportOptions With {
                .ChartOutputMode = HtmlChartOutputMode.Embed,
                .ChartRendering = New ChartExportOptions With {.Format = format, .RasterEncoder = New SkiaChartRasterEncoder()},
                .ResourceLimits = New HtmlExportResourceLimits(maxImageDimension:=192, maxImagePixels:=192 * 96)}
            Assert.That(AssetUrls(workbook.ExportSheetToHtml("Data", options).ToString()).Single(), Does.StartWith("data:image/" & mimeSubtype & ";base64,"))
            AssertLimit(workbook, options, New HtmlExportResourceLimits(maxImagePixels:=192 * 96 - 1),
                        NameOf(HtmlExportResourceLimits.MaxImagePixels), 192 * 96)
        End Using
    End Sub

    <Test>
    Public Sub OpenXmlHtmlMedia_AbortsBeforeReplacingFilesOrPublishingAssets()
        Dim options As New HtmlSheetExportOptions With {.PictureOutputMode = HtmlPictureOutputMode.Files}
        Dim target = Path.Combine(_directory, "protected.html")
        Using workbook = CreateHtmlMediaWorkbook(Nothing)
            workbook.ExportSheetToHtml("Data", target, options)
        End Using
        Dim oldHtml = File.ReadAllText(target)
        Dim oldDirectories = Directory.GetDirectories(_directory)
        Dim oldAssets = AssertFileAssets(target)
        Dim sinkCalls = 0
        options.AssetSink = Sub(batch) sinkCalls += 1
        Using workbook = CreateHtmlMediaWorkbook(Nothing, externalPicture:=True)
            Dim failure = Assert.ThrowsAsync(Of NotSupportedException)(Function() workbook.ExportSheetToHtmlFileAsync("Data", target, options))
            Assert.That(failure.Message, Does.Contain("Front").And.Contain("Data").And.Contain("Linked"))
            Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToHtml("Data", options))
            options.FirstRowIndex = 100
            Assert.That(AssetUrls(workbook.ExportSheetToHtml("Data", options).ToString()), [Is].Empty)
            options.FirstRowIndex = 0
        End Using
        Using workbook = CreateHtmlMediaWorkbook(Nothing, svgPicture:=True)
            Dim failure = Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToHtml("Data", target, options))
            Assert.That(failure.Message, Does.Contain("image/svg+xml").And.Contain("Data"))
        End Using
        Using workbook = CreateHtmlMediaWorkbook(Nothing), cancellation As New CancellationTokenSource()
            options.ResourceLimits = New HtmlExportResourceLimits(maxGraphics:=1)
            Assert.ThrowsAsync(Of HtmlExportLimitExceededException)(Function() workbook.ExportSheetToHtmlFileAsync("Data", target, options))
            options.ResourceLimits = Nothing
            options.CancellationToken = cancellation.Token
            cancellation.Cancel()
            Assert.CatchAsync(Of OperationCanceledException)(Function() workbook.ExportSheetToHtmlFileAsync("Data", target, options))
        End Using
        Assert.That(File.ReadAllText(target), [Is].EqualTo(oldHtml))
        Assert.That(Directory.GetDirectories(_directory), [Is].EquivalentTo(oldDirectories))
        Assert.That(AssertFileAssets(target).Select(Function(bytes) Convert.ToBase64String(bytes)), [Is].EquivalentTo(oldAssets.Select(Function(bytes) Convert.ToBase64String(bytes))))
        Assert.That(Directory.GetFiles(_directory, "*.tmp"), [Is].Empty)
        Assert.That(sinkCalls, [Is].Zero)
    End Sub

    <Test>
    Public Sub OpenXmlHtmlMedia_UncachedLinkedChartValuesUseTheHtmlFormulaPolicy()
        Using workbook = CreateHtmlMediaWorkbook("clustered", useFormula:=True)
            Dim options As New HtmlSheetExportOptions With {
                .ChartOutputMode = HtmlChartOutputMode.Embed, .FirstRowIndex = 1,
                .ChartRendering = New ChartExportOptions With {.UseCurrentWorksheetValues = True}}
            Assert.Throws(Of MissingCalculatedCellValueException)(Sub() workbook.ExportSheetToHtml("Data", options))
            options.MissingFormulaResultText = "5"
            Dim replaced = AssetUrls(workbook.ExportSheetToHtml("Data", options).ToString()).Single()
            options.MissingFormulaResultText = Nothing
            options.FormulaCalculationMode = FormulaCalculationMode.CalculateIfMissing
            Dim calculated = AssetUrls(workbook.ExportSheetToHtml("Data", options).ToString()).Single()
            Assert.That(calculated, [Is].EqualTo(replaced))
        End Using
    End Sub

    Private Shared Sub AssertLimit(workbook As OpenXmlExcelDataOperations, options As HtmlSheetExportOptions, limits As HtmlExportResourceLimits,
                                   limitName As String, required As Long)
        options.ResourceLimits = limits
        Dim failure = Assert.Throws(Of HtmlExportLimitExceededException)(Sub() workbook.ExportSheetToHtml("Data", options))
        Assert.That(failure.LimitName, [Is].EqualTo(limitName))
        Assert.That(failure.Requested, [Is].EqualTo(required))
    End Sub

    Private Shared Function AssetUrls(html As String) As String()
        Return Regex.Matches(html, "<img src=""([^""]+)""").Cast(Of Match)().Select(Function(match) match.Groups(1).Value).ToArray()
    End Function

    Private Shared Function AssertFileAssets(fileName As String) As Byte()()
        Dim result As New List(Of Byte())()
        For Each url In AssetUrls(File.ReadAllText(fileName))
            If url.StartsWith("data:", StringComparison.Ordinal) Then Continue For
            Assert.That(url, Does.Match("^(charts|pictures)-[0-9a-f]{32}/(chart|picture)-[0-9]{4}\.(svg|png)$"))
            Dim pathName = Path.Combine(Path.GetDirectoryName(fileName), url.Replace("/"c, Path.DirectorySeparatorChar))
            result.Add(File.ReadAllBytes(pathName))
        Next
        Return result.ToArray()
    End Function

    Private Shared Function CreateHtmlMediaWorkbook(group As String, Optional pictureSize As Integer = 0,
                                                    Optional externalPicture As Boolean = False, Optional svgPicture As Boolean = False,
                                                    Optional useFormula As Boolean = False, Optional anchorKind As String = "absoluteAnchor") As OpenXmlExcelDataOperations
        Using buffer As New MemoryStream()
            Using doc = SpreadsheetDocument.Create(buffer, SpreadsheetDocumentType.Workbook)
                Dim book = doc.AddWorkbookPart()
                Dim area = book.AddNewPart(Of WorksheetPart)()
                Dim hidden = book.AddNewPart(Of WorksheetPart)()
                Dim clean = book.AddNewPart(Of WorksheetPart)()
                Dim tab = book.AddNewPart(Of ChartsheetPart)()
                Dim areaDrawing = area.AddNewPart(Of DrawingsPart)()
                Dim hiddenDrawing = hidden.AddNewPart(Of DrawingsPart)()
                Dim tabDrawing = tab.AddNewPart(Of DrawingsPart)()
                Dim firstCell = If(useFormula, New Cell(New CellFormula("2+3")) With {.CellReference = "A1"}, ValueCell("A1", 5))
                Dim data As New SheetData(
                    New Row(firstCell, New Cell(New InlineString(New Text("Visible grid"))) With {
                            .CellReference = "B1", .DataType = CellValues.InlineString}) With {.RowIndex = 1UI},
                    New Row(ValueCell("A2", -2)) With {.RowIndex = 2UI},
                    New Row(ValueCell("A3", 9)) With {.RowIndex = 3UI})
                area.Worksheet = New Worksheet(data, New Drawing With {.Id = area.GetIdOfPart(areaDrawing)})
                hidden.Worksheet = New Worksheet(New SheetData(), New Drawing With {.Id = hidden.GetIdOfPart(hiddenDrawing)})
                clean.Worksheet = New Worksheet(New SheetData())
                tab.Chartsheet = New Chartsheet(New Drawing With {.Id = tab.GetIdOfPart(tabDrawing)})
                book.Workbook = New Workbook(New Sheets(
                    New Sheet With {.Name = "Data", .Id = book.GetIdOfPart(area), .SheetId = 1UI},
                    New Sheet With {.Name = "Hidden", .Id = book.GetIdOfPart(hidden), .SheetId = 2UI, .State = SheetStateValues.Hidden},
                    New Sheet With {.Name = "No drawings", .Id = book.GetIdOfPart(clean), .SheetId = 3UI},
                    New Sheet With {.Name = "Chart tab", .Id = book.GetIdOfPart(tab), .SheetId = 4UI}))
                If group IsNot Nothing Then
                    AddChartFixturePart(areaDrawing, group, "1828800", "914400", useFormula, "absoluteAnchor")
                    AddChartFixturePart(tabDrawing, group, "5486400", "3657600", useFormula, "absoluteAnchor")
                End If
                AddHtmlPicture(areaDrawing, "Back", "Behind the chart", 11, 48, 30, If(pictureSize = 0, 100, pictureSize), first:=True, anchorKind:=anchorKind)
                AddHtmlPicture(areaDrawing, "Front", "Front <image> & text", 12, 125, 62, If(pictureSize = 0, 50, pictureSize),
                               decorated:=pictureSize = 0, external:=externalPicture, svg:=svgPicture)
                AddHtmlPicture(hiddenDrawing, "Hidden", "Hidden picture", 13, 0, 0, 4)
            End Using
            Return New OpenXmlExcelDataOperations(buffer.ToArray(), New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
                .DisableInitialCalculation = True, .DisableCalculationEngine = Not useFormula})
        End Using
    End Function

    Private Shared Sub AddHtmlPicture(drawing As DrawingsPart, name As String, alternativeText As String, id As Integer,
                                      x As Integer, y As Integer, size As Integer, Optional first As Boolean = False,
                                      Optional decorated As Boolean = False, Optional external As Boolean = False, Optional svg As Boolean = False, Optional anchorKind As String = "absoluteAnchor")
        Dim relationship As XAttribute
        If external Then
            Dim link = drawing.AddExternalRelationship(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", New Uri("https://example.invalid/image.png"))
            relationship = New XAttribute(HtmlRelationshipNs + "link", link.Id)
        Else
            Dim part = drawing.AddNewPart(Of ImagePart)(If(svg, "image/svg+xml", "image/png"))
            Using content As New MemoryStream(If(svg, Encoding.UTF8.GetBytes("<svg/>"), Convert.FromBase64String(HtmlPictureBase64)))
                part.FeedData(content)
            End Using
            relationship = New XAttribute(HtmlRelationshipNs + "embed", drawing.GetIdOfPart(part))
        End If
        Dim a = HtmlArtNs
        Dim d = HtmlDrawingNs
        Dim crop = If(decorated, New XElement(a + "srcRect", New XAttribute("l", 20000), New XAttribute("b", 10000)), Nothing)
        Dim rotation = If(decorated, New XElement(a + "xfrm", New XAttribute("rot", 900000)), Nothing)
        Dim extent As New XElement(d + "ext", New XAttribute("cx", size * 9525L), New XAttribute("cy", size * 9525L))
        Dim start As XElement
        Dim finish As XElement
        Select Case anchorKind
            Case "twoCellAnchor"
                start = HtmlMarker("from", x, y)
                finish = HtmlMarker("to", x + size, y + size)
            Case "oneCellAnchor"
                start = HtmlMarker("from", x, y)
                finish = extent
            Case Else
                start = New XElement(d + "pos", New XAttribute("x", x * 9525L), New XAttribute("y", y * 9525L))
                finish = extent
        End Select
        Dim picture As New XElement(d + anchorKind, start, finish,
            New XElement(d + "pic",
                New XElement(d + "nvPicPr", New XElement(d + "cNvPr", New XAttribute("id", id),
                    New XAttribute("name", name), New XAttribute("descr", alternativeText)), New XElement(d + "cNvPicPr")),
                New XElement(d + "blipFill", New XElement(a + "blip", relationship), crop,
                    New XElement(a + "stretch", New XElement(a + "fillRect"))),
                New XElement(d + "spPr", rotation, New XElement(a + "prstGeom", New XAttribute("prst", "rect"), New XElement(a + "avLst")))),
            New XElement(d + "clientData"))
        Dim root = If(drawing.WorksheetDrawing Is Nothing, New XElement(d + "wsDr"), XElement.Parse(drawing.WorksheetDrawing.OuterXml))
        If first Then
            root.AddFirst(picture)
        Else
            root.Add(picture)
        End If
        drawing.WorksheetDrawing = New Xdr.WorksheetDrawing(root.ToString(SaveOptions.DisableFormatting))
    End Sub
    Private Shared Function HtmlMarker(tag As String, x As Integer, y As Integer) As XElement
        Dim d = HtmlDrawingNs
        Return New XElement(d + tag, New XElement(d + "col", x \ 64), New XElement(d + "colOff", (x Mod 64) * 9525),
                            New XElement(d + "row", y \ 20), New XElement(d + "rowOff", (y Mod 20) * 9525))
    End Function

End Class
