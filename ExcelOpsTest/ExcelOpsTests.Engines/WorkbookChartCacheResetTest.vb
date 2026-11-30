Imports System.IO
Imports System.IO.Compression
Imports System.Text
Imports System.Xml.Linq
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsOptions
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    Private Shared ReadOnly CacheChartNs As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    Private Shared ReadOnly CacheChartExNs As XNamespace = "http://schemas.microsoft.com/office/drawing/2014/chartex"

    <TestCase("OpenXML", False)>
    <TestCase("EPPlus4", False)>
    <TestCase("EPPlusPolyform", False)>
    <TestCase("EPPlus4", True)>
    <TestCase("EPPlusPolyform", True)>
    Public Sub WorkbookChartCacheReset_ClearsCellAndChartCachesWhenSaving(engine As String, encrypted As Boolean)
        Dim input = Path.Combine(_directory, "cached.xlsx")
        Dim kept = Path.Combine(_directory, "kept.xlsx")
        Dim saved = Path.Combine(_directory, "reset.xlsx")
        WriteChartCacheFixture(input)
        Using document = SpreadsheetDocument.Open(input, False)
            VerifyClassicChartCaches(document, True)
        End Using
        Dim password = If(encrypted, "Synthetic-only password", Nothing)
        Dim options As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {
            .DisableInitialCalculation = True, .DisableCalculationEngine = True}
        If Not encrypted Then
            WithCacheFixture(engine, input, options,
                Sub(workbook) workbook.SaveCopyAs(kept, False, SaveOptionsForDisabledCalculationEngines.NoReset))
            Using document = SpreadsheetDocument.Open(kept, False)
                VerifyClassicChartCaches(document, True)
            End Using
        Else
            ' Create an encrypted input using the engine under test.
            If engine = "EPPlus4" Then
                Using package As New CompuMaster.Epplus4.ExcelPackage(New FileInfo(input))
                    package.SaveAs(New FileInfo(kept), password)
                End Using
            Else
                ExcelOpsTests.Engines.EpplusPolyformEditionOpsTest.AssignLicenseContext()
                Using package As New OfficeOpenXml.ExcelPackage(New FileInfo(input))
                    package.SaveAs(New FileInfo(kept), password)
                End Using
            End If
            input = kept
        End If

        Dim original = File.ReadAllBytes(input)
        options.PasswordForOpening = password
        WithCacheFixture(engine, input, options,
            Sub(workbook) workbook.SaveCopyAs(saved, False, SaveOptionsForDisabledCalculationEngines.AlwaysResetCalculatedValuesForForcedCellRecalculation))
        If encrypted Then Assert.That(File.ReadAllBytes(saved).Take(8), [Is].EqualTo(New Byte() {&HD0, &HCF, &H11, &HE0, &HA1, &HB1, &H1A, &HE1}))
        Assert.That(File.ReadAllBytes(input), [Is].EqualTo(original))
        Using content = OpenResetWorkbookForInspection(engine, saved, password), document = SpreadsheetDocument.Open(content, False)
            VerifyClassicChartCaches(document, False)
            Dim cells = document.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants(Of Cell)().ToArray()
            Dim cell = cells.Single(Function(item) item.CellReference.Value = "A1")
            Assert.That(cell.CellFormula.Text, [Is].EqualTo("2+3"))
            Assert.That(cells.Single(Function(item) item.CellReference.Value = "B1").CellValue.Text, [Is].EqualTo("42"))
            Assert.That(cell.CellValue?.Text, [Is].Null.Or.Empty)
            Assert.That(document.WorkbookPart.Workbook.CalculationProperties.FullCalculationOnLoad.Value, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub WorkbookChartCacheReset_DropsOnlyChartPreviewImageRelationships()
        Dim input = Path.Combine(_directory, "preview.xlsx")
        Dim saved = Path.Combine(_directory, "preview-reset.xlsx")
        WriteChartCacheFixture(input)
        Dim previewPaths As String()
        Dim actualPicturePath As String
        Using document = SpreadsheetDocument.Open(input, True)
            Dim drawing = document.WorkbookPart.WorksheetParts.Single().DrawingsPart
            Dim chart = drawing.AddNewPart(Of ExtendedChartPart)("rIdSyntheticExtended")
            Dim chartPreview = AddCacheFixtureImage(chart, "rIdSyntheticChartPreview")
            Dim drawingPreview = AddCacheFixtureImage(drawing, "rIdSyntheticDrawingPreview")
            Dim storedPicture = AddCacheFixtureImage(drawing, "rIdSyntheticPicture")
            previewPaths = {chartPreview.Uri.OriginalString.TrimStart("/"c), drawingPreview.Uri.OriginalString.TrimStart("/"c)}
            actualPicturePath = storedPicture.Uri.OriginalString.TrimStart("/"c)
            Dim xdr As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
            Dim a As XNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main"
            Dim r As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            Dim mc As XNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006"
            Dim drawingXml = XElement.Parse(drawing.WorksheetDrawing.OuterXml)
            drawingXml.SetAttributeValue(XNamespace.Xmlns + "cx", CacheChartExNs.NamespaceName)
            drawingXml.SetAttributeValue(XNamespace.Xmlns + "mc", mc.NamespaceName)
            Dim placement = drawingXml.Elements(xdr + "absoluteAnchor").Single()
            Dim frame = New XElement(placement.Element(xdr + "graphicFrame"))
            Dim graphicData = frame.Descendants(a + "graphicData").Single()
            graphicData.SetAttributeValue("uri", CacheChartExNs.NamespaceName)
            graphicData.ReplaceNodes(New XElement(CacheChartExNs + "chart", New XAttribute(r + "id", "rIdSyntheticExtended")))
            Dim picture As Func(Of String, XElement) =
                Function(id) New XElement(xdr + "pic", New XElement(xdr + "blipFill", New XElement(a + "blip", New XAttribute(r + "embed", id))))
            Dim position = New XElement(placement)
            position.Element(xdr + "graphicFrame").ReplaceWith(New XElement(mc + "AlternateContent",
                New XElement(mc + "Choice", New XAttribute("Requires", "cx"), frame),
                New XElement(mc + "Fallback", picture("rIdSyntheticDrawingPreview"))))
            drawingXml.Add(position)
            Dim actualPicture = New XElement(placement)
            actualPicture.Element(xdr + "graphicFrame").ReplaceWith(picture("rIdSyntheticPicture"))
            drawingXml.Add(actualPicture)
            WriteCacheTestPart(drawing, drawingXml)
            Dim cachedLevel = New XElement(CacheChartExNs + "lvl", New XAttribute("ptCount", "1"),
                New XElement(CacheChartExNs + "pt", New XAttribute("idx", "0"), "77"))
            WriteCacheTestPart(chart, New XElement(CacheChartExNs + "chartSpace",
                New XAttribute("fallbackImg", chart.GetIdOfPart(chartPreview)),
                New XElement(CacheChartExNs + "chartData", New XElement(CacheChartExNs + "data", New XAttribute("id", "0"),
                    New XElement(CacheChartExNs + "numDim", New XAttribute("type", "val"),
                        New XElement(CacheChartExNs + "f", "Data!$A$1:$A$3"), cachedLevel),
                    New XElement(CacheChartExNs + "strDim", New XAttribute("type", "cat"), New XElement(cachedLevel))))))
        End Using

        Dim original = File.ReadAllBytes(input)
        Dim opt As New ExcelDataOperationsOptions(WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
        Using workbook As New OpenXmlExcelDataOperations(input, OpenMode.OpenExistingFile, opt)
            workbook.ResetCellValueFromFormulaCellInWholeWorkbook()
            workbook.SaveCopyAs(saved, False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(saved, False)
            VerifyClassicChartCaches(document, False)
            Dim drawing = document.WorkbookPart.WorksheetParts.Single().DrawingsPart
            Dim chart = drawing.GetPartsOfType(Of ExtendedChartPart)().Single()
            Dim xml = XElement.Parse(chart.ChartSpace.OuterXml)
            Assert.That(xml.Attribute("fallbackImg"), [Is].Null)
            Assert.That(chart.Parts, [Is].Empty)
            Assert.That(xml.Descendants(CacheChartExNs + "numDim").Single().Element(CacheChartExNs + "lvl"), [Is].Null)
            Assert.That(xml.Descendants(CacheChartExNs + "strDim").Single().Element(CacheChartExNs + "lvl"), [Is].Not.Null)
            Assert.That(xml.Descendants(CacheChartExNs + "f").Single().Value, [Is].EqualTo("Data!$A$1:$A$3"))
            Assert.That(drawing.Parts.Where(Function(part) TypeOf part.OpenXmlPart Is ImagePart).Select(Function(part) part.RelationshipId),
                        [Is].EqualTo({"rIdSyntheticPicture"}))
            Assert.That(drawing.WorksheetDrawing.Descendants(Of AlternateContentChoice)().Count(), [Is].EqualTo(1))
            Assert.That(drawing.WorksheetDrawing.Descendants(Of AlternateContentFallback)(), [Is].Empty)
        End Using
        Using compressed = File.OpenRead(saved), package As New ZipArchive(compressed)
            For Each preview In previewPaths
                Assert.That(package.GetEntry(preview), [Is].Null, preview)
            Next
            Assert.That(package.GetEntry(actualPicturePath), [Is].Not.Null)
        End Using
        Assert.That(File.ReadAllBytes(input), [Is].EqualTo(original))
    End Sub

    Private Shared Sub WithCacheFixture(engine As String, path As String, options As ExcelDataOperationsOptions, action As Action(Of ExcelDataOperationsBase))
        Dim workbook = OpenCacheFixture(engine, path, options)
        Try
            action(workbook)
        Finally
            workbook.Close()
        End Try
    End Sub

    Private Shared Function OpenCacheFixture(engine As String, path As String, options As ExcelDataOperationsOptions) As ExcelDataOperationsBase
        Select Case engine
            Case "OpenXML" : Return New OpenXmlExcelDataOperations(path, OpenMode.OpenExistingFile, options)
            Case "EPPlus4" : Return New EpplusFreeExcelDataOperations(path, OpenMode.OpenExistingFile, options)
            Case "EPPlusPolyform"
                ExcelOpsTests.Engines.EpplusPolyformEditionOpsTest.AssignLicenseContext()
                Return New EpplusPolyformExcelDataOperations(path, OpenMode.OpenExistingFile, options)
            Case Else : Throw New ArgumentException("Unknown test engine.", NameOf(engine))
        End Select
    End Function

    Private Shared Function OpenResetWorkbookForInspection(engine As String, path As String, password As String) As Stream
        If password Is Nothing Then Return File.OpenRead(path)
        If engine = "EPPlus4" Then
            Using package As New CompuMaster.Epplus4.ExcelPackage(New FileInfo(path), password)
                Dim snapshot As New MemoryStream()
                package.Encryption.IsEncrypted = False
                package.SaveAs(snapshot)
                ' EPPlus SaveAs writes from the package's current internal stream.
                snapshot.Position = 0
                Return snapshot
            End Using
        End If
        Using package As New OfficeOpenXml.ExcelPackage(New FileInfo(path), password)
            Dim snapshot As New MemoryStream()
            package.Encryption.IsEncrypted = False
            package.SaveAs(snapshot)
            snapshot.Position = 0
            Return snapshot
        End Using
    End Function

    Private Shared Sub WriteChartCacheFixture(path As String)
        Using workbook = ChartExportWorkbook("clustered")
            workbook.SaveCopyAs(path, False, SaveOptionsForDisabledCalculationEngines.NoReset)
        End Using
        Using document = SpreadsheetDocument.Open(path, True, New OpenSettings With {.AutoSave = False})
            Dim workbook = document.WorkbookPart
            Dim data = workbook.WorksheetParts.Single()
            Dim cell = data.Worksheet.Descendants(Of Cell)().First()
            cell.CellFormula = New CellFormula("2+3")
            data.Worksheet.Descendants(Of Row)().First().Append(ValueCell("B1", 42))
            ' Use the same SpreadsheetML namespace form as an Excel-authored input.
            Dim worksheetXml = XElement.Parse(data.Worksheet.OuterXml)
            For Each declaration In worksheetXml.Attributes().Where(Function(item) item.IsNamespaceDeclaration AndAlso
                item.Value = worksheetXml.Name.NamespaceName).ToArray()
                declaration.Remove()
            Next
            worksheetXml.SetAttributeValue("xmlns", worksheetXml.Name.NamespaceName)
            WriteCacheTestPart(data, worksheetXml)
            Dim drawings = {data.DrawingsPart, workbook.ChartsheetParts.Single().DrawingsPart}
            For Each drawing In drawings
                Dim chart = drawing.ChartParts.Single()
                Dim xml = XElement.Parse(chart.ChartSpace.OuterXml)
                Dim series = xml.Descendants(CacheChartNs + "ser").First()
                Dim literal = series.Descendants(CacheChartNs + "numLit").Single()
                Dim cache = New XElement(CacheChartNs + "numCache", literal.Elements())
                literal.ReplaceWith(New XElement(CacheChartNs + "numRef",
                    New XElement(CacheChartNs + "f", "Data!$A$1:$A$3"), cache))
                series.Element(CacheChartNs + "tx").ReplaceNodes(New XElement(CacheChartNs + "strRef",
                    New XElement(CacheChartNs + "f", "Data!$B$1"),
                    New XElement(CacheChartNs + "strCache", New XElement(CacheChartNs + "ptCount", New XAttribute("val", "1")),
                        New XElement(CacheChartNs + "pt", New XAttribute("idx", "0"), New XElement(CacheChartNs + "v", "Saved title")))))
                WriteCacheTestPart(chart, xml)
            Next
        End Using
    End Sub

    Private Shared Sub VerifyClassicChartCaches(document As SpreadsheetDocument, exists As Boolean)
        Dim workbook = document.WorkbookPart
        Dim drawings = workbook.WorksheetParts.Select(Function(sheet) sheet.DrawingsPart).
            Concat(workbook.ChartsheetParts.Select(Function(sheet) sheet.DrawingsPart)).ToArray()
        Assert.That(drawings.Length, [Is].EqualTo(2))
        For Each drawing In drawings
            Dim xml = XElement.Parse(drawing.ChartParts.Single().ChartSpace.OuterXml)
            Assert.That(xml.Descendants(CacheChartNs + "numRef").First().Element(CacheChartNs + "numCache") IsNot Nothing, [Is].EqualTo(exists))
            Assert.That(xml.Descendants(CacheChartNs + "numRef").First().Element(CacheChartNs + "f").Value, [Is].EqualTo("Data!$A$1:$A$3"))
            Assert.That(xml.Descendants(CacheChartNs + "strRef").First().Element(CacheChartNs + "strCache") IsNot Nothing, [Is].EqualTo(exists))
            Assert.That(xml.Descendants(CacheChartNs + "numLit"), [Is].Not.Empty)
        Next
    End Sub

    Private Shared Sub WriteCacheTestPart(part As OpenXmlPart, xml As XElement)
        Using input As New MemoryStream(Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting)))
            part.FeedData(input)
        End Using
    End Sub

    Private Shared Function AddCacheFixtureImage(owner As OpenXmlPart, id As String) As ImagePart
        Dim part = owner.AddNewPart(Of ImagePart)("image/png", id)
        Using input As New MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aG9sAAAAASUVORK5CYII="))
            part.FeedData(input)
        End Using
        Return part
    End Function
End Class
