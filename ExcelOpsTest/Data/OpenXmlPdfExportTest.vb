Imports System.Globalization
Imports System.IO
Imports System.Text
Imports CompuMaster.Excel.ExcelOps
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework
Imports UglyToad.PdfPig
Imports UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor
Imports PdfPage = UglyToad.PdfPig.Content.Page

<TestFixture>
Partial Public Class OpenXmlPdfExportTest

    Friend Shared ReadOnly PrinterWidthCases As TestCaseData() = {
        New TestCaseData(10, 100, 451.0, 2), New TestCaseData(10, 100, 451.7, 1),
        New TestCaseData(11, 100, 455.8, 2), New TestCaseData(11, 100, 456.5, 1),
        New TestCaseData(10, 80, 361.0, 2), New TestCaseData(10, 80, 361.5, 1),
        New TestCaseData(11, 80, 365.1, 2), New TestCaseData(11, 80, 365.7, 1)
    }

    <Test>
    Public Sub ExportPdf_UsesNormalFontSizeAndGermanHeaderStylesPerSection()
        Using source As New MemoryStream(), output As New MemoryStream()
            WritePrinterWidthWorkbook(source, 10, 100, 470)
            Using document = SpreadsheetDocument.Open(source, True)
                Dim sheet = document.WorkbookPart.WorksheetParts.First().Worksheet
                sheet.AddChild(New HeaderFooter(
                    New OddHeader("&L&""Arial,Fett""&16Strong&C&""Arial,Kursiv""Slanted&R&""Arial,Fett Kursiv""Both"),
                    New OddFooter("Default&L&""Arial,Bold""Bold&RPlain")))
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source)
                workbook.ExportSheetToPdfStream("Width", output)
            End Using
            Using pdf = PdfDocument.Open(output.ToArray())
                Dim words = pdf.GetPage(1).GetWords().ToDictionary(Function(word) word.Text, Function(word) word.Letters(0))
                Assert.That(words("Strong").PointSize, [Is].EqualTo(16).Within(0.1))
                For Each token In {"Slanted", "Both", "Default", "Bold", "Plain"}
                    Assert.That(words(token).PointSize, [Is].EqualTo(10).Within(0.1), token)
                Next
                Assert.That(words("Strong").FontName, [Is].EqualTo(words("Bold").FontName))
                Assert.That(words("Plain").FontName, [Is].EqualTo(words("Default").FontName))
                Using face = SkiaSharp.SKFontManager.Default.MatchFamily("Arial", SkiaSharp.SKFontStyle.Normal)
                    If String.Equals(face?.FamilyName, "Arial", StringComparison.OrdinalIgnoreCase) Then
                        Assert.That(words("Strong").FontName, Does.Contain("Bold"))
                        Assert.That(words("Slanted").FontName, Does.Contain("Italic").And.Not.Contain("Bold"))
                        Assert.That(words("Both").FontName, Does.Contain("Bold").And.Contain("Italic"))
                        Assert.That(words("Plain").FontName, Does.Not.Contain("Bold"))
                    End If
                End Using
            End Using
        End Using
    End Sub

    <TestCase("Arial")>
    <TestCase("Helvetica")>
    Public Sub ExportPdf_FitsUsingPrinterDigitAndRowMetrics(family As String)
        Using face = SkiaSharp.SKFontManager.Default.MatchFamily("Arial", SkiaSharp.SKFontStyle.Normal)
            If Not String.Equals(face?.FamilyName, "Arial", StringComparison.OrdinalIgnoreCase) Then Assert.Ignore("The reference uses Arial.")
        End Using
        Using source As New MemoryStream(), output As New MemoryStream()
            Using document = SpreadsheetDocument.Create(source, SpreadsheetDocumentType.Workbook)
                Dim workbook = document.AddWorkbookPart()
                workbook.Workbook = New Workbook(New Sheets())
                workbook.AddNewPart(Of WorkbookStylesPart)().Stylesheet = New Stylesheet(
                    New Fonts(New Font(New FontName With {.Val = family}, New FontSize With {.Val = 10})),
                    New CellStyleFormats(New CellFormat()), New CellFormats(New CellFormat()))
                Dim sheet = AddPdfSheet(workbook, 1UI, "Fit",
                    New Row(PdfText("A1", "Start")) With {.RowIndex = 1UI},
                    New Row(PdfText("A2", "Next")) With {.RowIndex = 2UI},
                    New Row(PdfText("M17", "Edge")) With {.RowIndex = 17UI},
                    New Row(PdfText("A18", "Last")) With {.RowIndex = 18UI}).Worksheet
                sheet.AddChild(New SheetProperties(New PageSetupProperties With {.FitToPage = True}))
                sheet.GetFirstChild(Of SheetFormatProperties)().DefaultRowHeight = 36
                sheet.GetFirstChild(Of SheetFormatProperties)().DefaultColumnWidth = 15
                sheet.Append(New PageMargins With {.Left = 0.3125, .Right = 0.3125, .Top = 1.0625, .Bottom = 1.0625, .Header = 0.2, .Footer = 0.2},
                    New PageSetup With {.PaperSize = 9UI, .Orientation = OrientationValues.Landscape, .FitToWidth = 1UI, .FitToHeight = 0UI})
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source)
                workbook.ExportSheetToPdfStream("Fit", output)
            End Using
            Using pdf = PdfDocument.Open(output.ToArray())
                Assert.That(pdf.NumberOfPages, [Is].EqualTo(2))
                Dim words = pdf.GetPage(1).GetWords().ToDictionary(Function(word) word.Text)
                Assert.That(words("Start").Letters(0).PointSize, [Is].EqualTo(7.4).Within(0.05))
                Assert.That(words("Start").BoundingBox.Bottom - words("Next").BoundingBox.Bottom, [Is].EqualTo(25.8).Within(0.1))
                Assert.That(words.ContainsKey("Edge"), [Is].True)
                Assert.That(PageText(pdf, 2), Does.Contain("Last"))
            End Using
        End Using
    End Sub

    <TestCase(False, 3)>
    <TestCase(True, 5)>
    Public Sub ExportPdf_PreservesOuterAndSharedBordersAcrossNarrowColumns(populated As Boolean, expectedLines As Integer)
        Using source As New MemoryStream(), output As New MemoryStream()
            Using document = SpreadsheetDocument.Create(source, SpreadsheetDocumentType.Workbook)
                Dim workbook = document.AddWorkbookPart()
                workbook.Workbook = New Workbook(New Sheets())
                Dim border As New Border(
                    New LeftBorder(New Color With {.Indexed = 1UI}) With {.Style = BorderStyleValues.Thin},
                    New RightBorder(New Color With {.Indexed = 1UI}) With {.Style = BorderStyleValues.Thin})
                workbook.AddNewPart(Of WorkbookStylesPart)().Stylesheet = New Stylesheet(
                    New Borders(border), New CellFormats(New CellFormat With {.BorderId = 0UI}),
                    New Colors(New IndexedColors(New RgbColor With {.Rgb = "FF000000"}, New RgbColor With {.Rgb = "FF336699"})))
                Dim row As New Row(PdfText("A1", "Left")) With {.RowIndex = 1UI}
                For Each address In {"B1", "C1"}
                    row.Append(If(populated, PdfText(address, "X"), New Cell With {.CellReference = address}))
                Next
                row.Append(PdfText("D1", "Right"))
                Dim sheet = AddPdfSheet(workbook, 1UI, "Edges", row).Worksheet
                sheet.AddChild(New Columns(New Column With {.Min = 2UI, .Max = 3UI, .Width = 0.14, .CustomWidth = True}))
                sheet.Append(New PageMargins With {.Left = 0.5, .Right = 0.5, .Top = 0.5, .Bottom = 0.5, .Header = 0.2, .Footer = 0.2})
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source)
                workbook.ExportSheetToPdfStream("Edges", output)
            End Using
            Using pdf = PdfDocument.Open(output.ToArray())
                Dim lines = pdf.GetPage(1).Paths.Where(Function(path) path.IsStroked).ToArray()
                Assert.That(lines.Length, [Is].EqualTo(expectedLines))
                Dim xs = lines.Select(Function(path) path.GetBoundingRectangle().Value.Left).OrderBy(Function(x) x).ToArray()
                Assert.That(xs.First(), [Is].EqualTo(36.48).Within(0.02))
                Assert.That(xs.Last(), [Is].EqualTo(36 + 2 * 115.5 + 1.5 - 0.48).Within(0.02))
                For Each line In lines
                    Assert.That(line.LineWidth, [Is].EqualTo(0.96).Within(0.01))
                    Dim rgb = line.StrokeColor.ToRGBValues()
                    Assert.That(rgb.Item1, [Is].EqualTo(0.2).Within(0.01))
                    Assert.That(rgb.Item2, [Is].EqualTo(0.4).Within(0.01))
                    Assert.That(rgb.Item3, [Is].EqualTo(0.6).Within(0.01))
                Next
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_DrawsEmbeddedHeaderPictureOnEveryPage()
        Dim fixture = TestEnvironment.FullPathOfExistingTestFile("test_data", "OpenXmlPdfAutomaticValueAxis.xlsx")
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
        Dim diagnostics As New List(Of String)
        Using workbook As New OpenXmlExcelDataOperations(fixture, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
              output As New MemoryStream()
            workbook.ExportSheetToPdfStream("PrintParity", output, New ExcelPdfExportOptions With {.ReportDiagnostic = AddressOf diagnostics.Add})
            Assert.That(diagnostics.Any(Function(message) message.Contains("&G")), [Is].False)
            Using document = PdfDocument.Open(output.ToArray())
                Assert.That(document.NumberOfPages, [Is].EqualTo(2))
                For pageNumber = 1 To document.NumberOfPages
                    Dim page = document.GetPage(pageNumber)
                    Dim image = page.GetImages().Single().Bounds
                    Assert.That(image.Width, [Is].EqualTo(120).Within(0.1))
                    Assert.That(image.Height, [Is].EqualTo(24).Within(0.1))
                    Assert.That((image.Left + image.Right) / 2, [Is].EqualTo(page.Width / 2).Within(0.5))
                    Assert.That(PageText(document, pageNumber), Does.Contain("Header text").And.Contain(
                        "Page " & pageNumber.ToString(CultureInfo.InvariantCulture) & " of 2"))
                Next
            End Using
        End Using
    End Sub

    <TestCaseSource(NameOf(PrinterWidthCases))>
    Public Sub ExportPdf_UsesThePrinterGridAtTheHorizontalPageBoundary(fontSize As Integer, zoom As Integer, printableWidth As Double, pages As Integer)
        Using font = SkiaSharp.SKFontManager.Default.MatchFamily("Arial", SkiaSharp.SKFontStyle.Normal)
            If Not String.Equals(font?.FamilyName, "Arial", StringComparison.OrdinalIgnoreCase) Then Assert.Ignore("The reference uses the Arial font.")
        End Using
        Using source As New MemoryStream(), output As New MemoryStream()
            WritePrinterWidthWorkbook(source, fontSize, zoom, printableWidth)
            Using workbook = OpenPdfBook(source)
                workbook.ExportSheetToPdfStream("Width", output)
            End Using
            Using document = PdfDocument.Open(output.ToArray())
                Assert.That(document.NumberOfPages, [Is].EqualTo(pages))
                Assert.That(PageText(document, 1), Does.Contain("L"))
                Assert.That(PageText(document, pages), Does.Contain("R"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_KeepsTheRightColumnOnTheSamePageAtTheA4WidthBoundary()
        Dim fixture = TestEnvironment.FullPathOfExistingTestFile("test_data", "OpenXmlPdfArialPageBoundary.xlsx")
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
        Using workbook As New OpenXmlExcelDataOperations(fixture, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
              output As New MemoryStream()
            workbook.ExportSheetToPdfStream("Layout10", output, New ExcelPdfExportOptions With {.Culture = CultureInfo.InvariantCulture})
            Using document = PdfDocument.Open(output.ToArray())
                Assert.That(document.NumberOfPages, [Is].EqualTo(3))
                For pageNumber = 1 To document.NumberOfPages
                    Dim words = document.GetPage(pageNumber).GetWords().Select(Function(word) word.Text).ToArray()
                    Assert.That(words, Does.Contain("LEFT"), $"page {pageNumber}, column A")
                    Assert.That(words.Any(Function(word) word.StartsWith("RIGH", StringComparison.Ordinal)), [Is].True, $"page {pageNumber}, column G")
                Next
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_UsesTenPointMajorUnitsForTheCompactColumnChart()
        Dim fixture = TestEnvironment.FullPathOfExistingTestFile("test_data", "OpenXmlPdfAutomaticValueAxis.xlsx")
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
        Using workbook As New OpenXmlExcelDataOperations(fixture, ExcelDataOperationsBase.OpenMode.OpenExistingFile, options),
              output As New MemoryStream()
            workbook.ExportSheetToPdfStream("PrintParity", output, New ExcelPdfExportOptions With {.Culture = CultureInfo.InvariantCulture})
            Using document = PdfDocument.Open(output.ToArray())
                Assert.That(ReadPdfNumericLabels(document.GetPage(1)), [Is].EqualTo({0, 10, 20, 30, 40}))
            End Using
        End Using
    End Sub

    Friend Shared Function ReadPdfNumericLabels(page As PdfPage) As Integer()
        Dim labels As New List(Of Integer)
        For Each word In page.GetWords()
            ' The source values print above the chart on the same page.
            If word.BoundingBox.Top > page.Height - 175 OrElse word.BoundingBox.Bottom < page.Height - 320 Then Continue For
            Dim value As Integer
            If Integer.TryParse(word.Text, NumberStyles.None, CultureInfo.InvariantCulture, value) Then labels.Add(value)
        Next
        labels.Sort()
        Return labels.ToArray()
    End Function

    <Test>
    Public Sub ExportPdf_UsesSelectionOrderPagesAndWorkbookVisibility()
        Using source = PdfBook(), workbook = OpenPdfBook(source), output As New MemoryStream()
            Dim api As ExcelDataOperationsBase = workbook
            api.ExportSheetsToPdfStream({"Second", "First"}, output, New ExcelPdfExportOptions With {.Culture = CultureInfo.InvariantCulture})
            Assert.That(output.CanWrite, [Is].True)
            Using pdf = PdfDocument.Open(output.ToArray())
                Assert.That(pdf.NumberOfPages, [Is].EqualTo(3))
                Assert.That(pdf.GetPage(1).Width, [Is].EqualTo(792).Within(0.1))
                Assert.That(pdf.GetPage(1).Height, [Is].EqualTo(612).Within(0.1))
                Assert.That(PageText(pdf, 1), Does.Contain("SecondMarker"))
                Assert.That(pdf.GetPage(2).Width, [Is].EqualTo(595.28).Within(1))
                Assert.That(pdf.GetPage(2).Height, [Is].EqualTo(841.89).Within(1))
                Assert.That(PageText(pdf, 2), Does.Contain("TitleMarker").And.Contain("FirstMarker").And.Contain("Page 2 of 3"))
                Assert.That(PageText(pdf, 2), Does.Not.Contain("HiddenMarker").And.Not.Contain("OutsideMarker").And.Not.Contain("BreakMarker"))
                Assert.That(PageText(pdf, 3), Does.Contain("TitleMarker").And.Contain("BreakMarker").And.Contain("Page 3 of 3"))
            End Using
            output.SetLength(0)
            api.ExportWorkbookToPdfStream(output, New ExcelPdfExportOptions With {.FromPageIndex = 1, .ToPageIndex = 1})
            Using pdf = PdfDocument.Open(output.ToArray())
                Assert.That(pdf.NumberOfPages, [Is].EqualTo(1))
                Assert.That(PageText(pdf, 1), Does.Contain("BreakMarker").And.Not.Contain("HiddenSheetMarker"))
            End Using
            output.SetLength(0)
            api.ExportSheetToPdfStream("First", output, New ExcelPdfExportOptions With {.IgnorePrintAreas = True})
            Using pdf = PdfDocument.Open(output.ToArray())
                Assert.That(PageText(pdf, 2), Does.Contain("OutsideMarker"))
            End Using
        End Using
    End Sub

    ' Excel suppresses all print titles if a saved title component points to a deleted band.
    <TestCase("First!$1:$1,First!#REF!")>
    <TestCase("First!#REF!,First!$A:$A")>
    <TestCase("First!#REF!,First!#REF!")>
    <TestCase("#REF!")>
    Public Sub ExportPdf_IgnoresPrintTitlesWithDeletedComponents(printTitles As String)
        Using source = PdfBook()
            Using document = SpreadsheetDocument.Open(source, True)
                Dim book = document.WorkbookPart
                Dim names = book.Workbook.DefinedNames.Elements(Of DefinedName)()
                names.Single(Function(item) item.Name.Value = "_xlnm.Print_Titles").Text = printTitles
                names.Single(Function(item) item.Name.Value = "_xlnm.Print_Area").Text = "First!$B$2:$C$4"
                Dim first = book.Workbook.Sheets.Elements(Of Sheet)().First()
                Dim sheet = DirectCast(book.GetPartById(first.Id.Value), WorksheetPart)
                Dim rows = sheet.Worksheet.GetFirstChild(Of SheetData)().Elements(Of Row)().ToArray()
                rows(0).Append(PdfText("B1", "RowTitle"))
                rows(1).Append(PdfText("B2", "PageOne"))
                rows(3).Append(PdfText("B4", "PageTwo"))
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source), output As New MemoryStream()
                workbook.ExportSheetToPdfStream("First", output)
                Using pdf = PdfDocument.Open(output.ToArray())
                    Assert.That(pdf.NumberOfPages, [Is].EqualTo(2))
                    Assert.That(PageText(pdf, 1), Does.Contain("PageOne").And.Not.Contain("RowTitle").And.Not.Contain("FirstMarker"))
                    Assert.That(PageText(pdf, 2), Does.Contain("PageTwo").And.Not.Contain("RowTitle").And.Not.Contain("BreakMarker"))
                End Using
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_RequiresMissingFormulaValuesUnlessPolicyAllowsAnAlternative()
        Using source = PdfBook(includeMissingFormula:=True), workbook = OpenPdfBook(source), output As New MemoryStream()
            Assert.Throws(Of MissingCalculatedCellValueException)(Sub() workbook.ExportSheetToPdfStream("First", output))
            Assert.That(output.Length, [Is].Zero)
            Dim messages As New List(Of String)
            workbook.ExportSheetToPdfStream("First", output, New ExcelPdfExportOptions With {.ReportDiagnostic = AddressOf messages.Add})
            Assert.That(messages.Any(Function(message) message.Contains("B4")), [Is].True)
            Assert.That(workbook.HasMissingCachedFormulaResult("First", 3, 1), [Is].True)
            output.SetLength(0)
            workbook.ExportSheetToPdfStream("First", output, New ExcelPdfExportOptions With {.FormulaCalculationMode = FormulaCalculationMode.CalculateIfMissing})
            Assert.That(workbook.HasMissingCachedFormulaResult("First", 3, 1), [Is].False)
            Using pdf = PdfDocument.Open(output.ToArray())
                Assert.That(PageText(pdf, 2), Does.Contain("2468"))
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_UsesExistingFileEntryPointsAndPreservesDestinationOnFailure()
        Dim file = Path.Combine(TestContext.CurrentContext.WorkDirectory, "openxml-pdf-" & Guid.NewGuid().ToString("N") & ".pdf")
        Try
            Using source = PdfBook(), workbook = OpenPdfBook(source)
                workbook.ExportWorkbookToPdf(file)
                Using pdf = PdfDocument.Open(file)
                    Assert.That(pdf.NumberOfPages, [Is].EqualTo(3))
                End Using
                Dim previous = FileBytes(file)
                Assert.Throws(Of ArgumentOutOfRangeException)(Sub() workbook.ExportWorkbookToPdf(file, fromPageIndex:=20))
                Assert.That(FileBytes(file), [Is].EqualTo(previous))
                workbook.ExportSheetsToPdf({"Second"}, file)
                Using pdf = PdfDocument.Open(file)
                    Assert.That(pdf.NumberOfPages, [Is].EqualTo(1))
                    Assert.That(PageText(pdf, 1), Does.Contain("SecondMarker"))
                End Using
            End Using
        Finally
            IO.File.Delete(file)
        End Try
    End Sub

    <Test>
    Public Sub ExportPdf_IsRepeatableAndAcceptsANonSeekableDestination()
        Using source = PdfBook(), workbook = OpenPdfBook(source), output As New MemoryStream(), wrapper As New PdfWriteOnlyStream(output)
            workbook.ExportWorkbookToPdfStream(wrapper)
            Dim first = output.ToArray()
            output.SetLength(0)
            workbook.ExportWorkbookToPdfStream(wrapper)
            Assert.That(output.ToArray(), [Is].EqualTo(first))
            Assert.That(wrapper.CanWrite, [Is].True)
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_RendersTheMixedExcelWorkbookHeadlessly()
        Dim source = Path.Combine(TestContext.CurrentContext.TestDirectory, "test_data", "OpenXmlPdfMixedPrintLayout.xlsx")
        Dim messages As New List(Of String)
        Dim settings As New ExcelPdfExportOptions With {
            .Culture = CultureInfo.GetCultureInfo("en-US"),
            .ReportDiagnostic = AddressOf messages.Add
        }
        Dim loadOptions As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
        Using workbook As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, loadOptions),
              output As New MemoryStream()
            workbook.ExportSheetsToPdfStream({"Chart Data", "Chart View"}, output, settings)
            Using pdf = PdfDocument.Open(output.ToArray())
                Assert.That(pdf.NumberOfPages, [Is].EqualTo(3))
                Assert.That(PageText(pdf, 1), Does.Contain("FirstChart").And.Contain("PageOneMarker").And.Contain("12.5%"))
                Assert.That(PageText(pdf, 2), Does.Contain("PageTwoMarker").And.Not.Contain("HiddenMarker"))
                Assert.That(pdf.GetPage(1).GetImages().Any(), [Is].True)
                Assert.That(PageText(pdf, 3), Does.Contain("StandaloneChart"))
            End Using
            Dim first = output.ToArray()
            output.SetLength(0)
            workbook.ExportSheetsToPdfStream({"Chart Data", "Chart View"}, output, settings)
            Assert.That(output.ToArray(), [Is].EqualTo(first))
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_UpdatesHeaderAndFooterFieldsOnSelectedPages()
        Dim source = Path.Combine(Path.GetTempPath(), "PdfHdr-" & Guid.NewGuid().ToString("N").Substring(0, 8) & ".xlsx")
        Try
            Using contents = PdfBook()
                File.WriteAllBytes(source, contents.ToArray())
            End Using
            Using document = SpreadsheetDocument.Open(source, True)
                Dim book = document.WorkbookPart
                Dim definition = book.Workbook.Sheets.Elements(Of Sheet)().First()
                definition.Name = "Renamed"
                For Each name In book.Workbook.DefinedNames.Elements(Of DefinedName)()
                    name.Text = name.Text.Replace("First!", "Renamed!")
                Next
                Dim sheet = DirectCast(book.GetPartById(definition.Id.Value), WorksheetPart).Worksheet
                Dim setup = sheet.GetFirstChild(Of PageSetup)()
                setup.FirstPageNumber = 8UI
                setup.UseFirstPageNumber = True
                sheet.GetFirstChild(Of HeaderFooter)().Remove()
                sheet.AddChild(New HeaderFooter(
                    New FirstHeader("&LFirstVariant &A&RNumber &P"),
                    New EvenHeader("&LEvenVariant &A&RNumber &P"),
                    New EvenFooter("&LFile &F&C&08Folder &Z&RTotal &N Offset &P+2 &&")) With {
                        .DifferentFirst = True, .DifferentOddEven = True})
            End Using
            Dim loadOptions As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly) With {.DisableInitialCalculation = True}
            Using workbook As New OpenXmlExcelDataOperations(source, ExcelDataOperationsBase.OpenMode.OpenExistingFile, loadOptions),
                  output As New MemoryStream()
                workbook.ExportSheetToPdfStream("Renamed", output, New ExcelPdfExportOptions With {.FromPageIndex = 1, .ToPageIndex = 1})
                Using pdf = PdfDocument.Open(output.ToArray())
                    Assert.That(pdf.NumberOfPages, [Is].EqualTo(1))
                    Dim content = PageText(pdf, 1)
                    Assert.That(content, Does.Contain("EvenVariant Renamed").And.Contain("Number 9").And.Contain("Total 2 Offset 11 &"))
                    Assert.That(content, Does.Contain("File " & Path.GetFileName(source)).And.Contain("Folder " & Path.GetTempPath()))
                End Using
            End Using
        Finally
            File.Delete(source)
        End Try
    End Sub

    <TestCase(1UI, 612, 792)>
    <TestCase(5UI, 612, 1008)>
    <TestCase(8UI, 842, 1191)>
    <TestCase(9UI, 595, 842)>
    <TestCase(11UI, 420, 595)>
    Public Sub ExportPdf_UsesTheSavedPaperSizeInLandscape(paperSize As UInteger, portraitWidth As Integer, portraitHeight As Integer)
        Using source = PdfBook()
            Using document = SpreadsheetDocument.Open(source, True)
                Dim sheet = document.WorkbookPart.WorksheetParts.ElementAt(1).Worksheet
                sheet.GetFirstChild(Of PageSetup)().PaperSize = paperSize
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source), output As New MemoryStream()
                workbook.ExportSheetToPdfStream("Second", output)
                Using pdf = PdfDocument.Open(output.ToArray())
                    Assert.That(pdf.NumberOfPages, [Is].EqualTo(1))
                    Assert.That(pdf.GetPage(1).Width, [Is].EqualTo(portraitHeight).Within(1))
                    Assert.That(pdf.GetPage(1).Height, [Is].EqualTo(portraitWidth).Within(1))
                End Using
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_UsesPrintedHeadingsAndGridlinesWithZoom()
        Using source = PdfBook()
            Using document = SpreadsheetDocument.Open(source, True)
                Dim sheet = document.WorkbookPart.WorksheetParts.ElementAt(1).Worksheet
                sheet.AddChild(New PrintOptions With {.Headings = True, .GridLines = True})
                sheet.GetFirstChild(Of PageSetup)().Scale = 125UI
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source), output As New MemoryStream()
                workbook.ExportSheetToPdfStream("Second", output)
                Using pdf = PdfDocument.Open(output.ToArray())
                    Assert.That(pdf.NumberOfPages, [Is].EqualTo(1))
                    Dim page = pdf.GetPage(1)
                    Dim words = page.GetWords().Select(Function(word) word.Text).ToArray()
                    Assert.That(words, Does.Contain("A").And.Contain("1").And.Contain("SecondMarker"))
                    Assert.That(page.Paths.Any(Function(path) path.IsStroked), [Is].True, "printed grid lines")
                End Using
            End Using
        End Using
    End Sub

    <Test>
    Public Sub ExportPdf_ReportsAnUnsupportedHeaderImageField()
        Using source = PdfBook()
            Using document = SpreadsheetDocument.Open(source, True)
                Dim sheet = document.WorkbookPart.WorksheetParts.ElementAt(1).Worksheet
                sheet.AddChild(New HeaderFooter(New OddHeader("&C&G")))
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source), output As New MemoryStream()
                Dim failure = Assert.Throws(Of NotSupportedException)(Sub() workbook.ExportSheetToPdfStream("Second", output))
                Assert.That(failure.Message, Does.Contain("&G"))
                Assert.That(output.Length, [Is].Zero)
                Dim messages As New List(Of String)
                workbook.ExportSheetToPdfStream("Second", output, New ExcelPdfExportOptions With {.ReportDiagnostic = AddressOf messages.Add})
                Assert.That(messages.Where(Function(message) message.Contains("&G")).Count(), [Is].EqualTo(1))
                Using pdf = PdfDocument.Open(output.ToArray())
                    Assert.That(PageText(pdf, 1), Does.Contain("SecondMarker"))
                End Using
            End Using
        End Using
    End Sub

    Private Shared Function FileBytes(path As String) As Byte()
        Return IO.File.ReadAllBytes(path)
    End Function

    Private Shared Function PageText(pdf As PdfDocument, number As Integer) As String
        Return ContentOrderTextExtractor.GetText(pdf.GetPage(number))
    End Function

    Private Shared Function OpenPdfBook(stream As Stream) As OpenXmlExcelDataOperations
        Return New OpenXmlExcelDataOperations(stream, New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) With {.DisableInitialCalculation = True, .DisableCalculationEngine = False})
    End Function

    Friend Shared Sub WritePrinterWidthWorkbook(output As Stream, fontSize As Integer, zoom As Integer, printableWidth As Double)
        Const rightMargin As Double = 70.866
        Const paperWidth As Double = 210.0 * 72 / 25.4
        Dim widths = If(fontSize = 10,
            {3.5703125, 37.28515625, 8.140625, 8.140625, 8.140625, 8.140625, 8.140625},
            Enumerable.Repeat(10.625, 7).ToArray())
        Using document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
            Dim workbook = document.AddWorkbookPart()
            workbook.Workbook = New Workbook(New Sheets())
            Dim styles = workbook.AddNewPart(Of WorkbookStylesPart)()
            styles.Stylesheet = New Stylesheet(
                New Fonts(New Font(New FontSize With {.Val = fontSize}, New FontName With {.Val = "Arial"})),
                New Fills(New Fill(New PatternFill With {.PatternType = PatternValues.None}), New Fill(New PatternFill With {.PatternType = PatternValues.Gray125})),
                New Borders(New Border()), New CellStyleFormats(New CellFormat()), New CellFormats(New CellFormat With {.FormatId = 0UI}),
                New CellStyles(New CellStyle With {.Name = "Normal", .FormatId = 0UI, .BuiltinId = 0UI}))
            Dim sheet = AddPdfSheet(workbook, 1UI, "Width",
                New Row(PdfText("A1", "L")) With {.RowIndex = 1UI}, New Row(PdfText("G20", "R")) With {.RowIndex = 20UI})
            Dim columns As New Columns()
            For index = 0 To widths.Length - 1
                columns.Append(New Column With {.Min = CUInt(index + 1), .Max = CUInt(index + 1), .Width = widths(index), .CustomWidth = True})
            Next
            sheet.Worksheet.InsertBefore(columns, sheet.Worksheet.GetFirstChild(Of SheetData)())
            sheet.Worksheet.Append(New PageMargins With {.Left = (paperWidth - rightMargin - printableWidth) / 72,
                .Right = rightMargin / 72, .Top = 0.75, .Bottom = 0.75, .Header = 0.3, .Footer = 0.3},
                New PageSetup With {.PaperSize = 9UI, .Orientation = OrientationValues.Portrait, .Scale = CUInt(zoom)})
            workbook.Workbook.Append(New DefinedNames(New DefinedName("Width!$A$1:$G$20") With {.Name = "_xlnm.Print_Area", .LocalSheetId = 0UI}))
        End Using
        output.Position = 0
    End Sub

    Private Shared Function PdfBook(Optional includeMissingFormula As Boolean = False) As MemoryStream
        Dim bytes As New MemoryStream()
        Using document = SpreadsheetDocument.Create(bytes, SpreadsheetDocumentType.Workbook)
            Dim workbook = document.AddWorkbookPart()
            workbook.Workbook = New Workbook(New Sheets())
            Dim first = AddPdfSheet(workbook, 1UI, "First",
                New Row(PdfText("A1", "TitleMarker")) With {.RowIndex = 1UI},
                New Row(PdfText("A2", "FirstMarker")) With {.RowIndex = 2UI},
                New Row(PdfText("A3", "HiddenMarker")) With {.RowIndex = 3UI, .Hidden = True},
                New Row(PdfText("A4", "BreakMarker")) With {.RowIndex = 4UI},
                New Row(PdfText("A5", "OutsideMarker")) With {.RowIndex = 5UI})
            If includeMissingFormula Then first.Worksheet.GetFirstChild(Of SheetData)().Elements(Of Row)().ElementAt(3).
                Append(New Cell(New CellFormula("1234*2")) With {.CellReference = "B4"})
            first.Worksheet.Append(New PageMargins With {.Left = 0.5, .Right = 0.5, .Top = 0.75, .Bottom = 0.75, .Header = 0.3, .Footer = 0.3},
                New PageSetup With {.PaperSize = 9UI},
                New HeaderFooter(New OddFooter("&RPage &P of &N")),
                New RowBreaks(New Break With {.Id = 3UI, .Min = 0UI, .Max = 16383UI, .ManualPageBreak = True}))
            Dim second = AddPdfSheet(workbook, 2UI, "Second", New Row(PdfText("A1", "SecondMarker")) With {.RowIndex = 1UI})
            second.Worksheet.Append(New PageSetup With {.PaperSize = 1UI, .Orientation = OrientationValues.Landscape})
            AddPdfSheet(workbook, 3UI, "Hidden", New Row(PdfText("A1", "HiddenSheetMarker")) With {.RowIndex = 1UI})
            workbook.Workbook.Sheets.Elements(Of Sheet)().Last().State = SheetStateValues.Hidden
            workbook.Workbook.Append(New DefinedNames(
                New DefinedName("First!$A$2:$B$4") With {.Name = "_xlnm.Print_Area", .LocalSheetId = 0UI},
                New DefinedName("First!$1:$1") With {.Name = "_xlnm.Print_Titles", .LocalSheetId = 0UI}))
        End Using
        bytes.Position = 0
        Return bytes
    End Function

    Private Shared Function AddPdfSheet(workbook As WorkbookPart, id As UInteger, name As String, ParamArray rows As Row()) As WorksheetPart
        Dim part = workbook.AddNewPart(Of WorksheetPart)()
        part.Worksheet = New Worksheet(New SheetFormatProperties With {.DefaultRowHeight = 17, .DefaultColumnWidth = 22}, New SheetData(rows))
        workbook.Workbook.Sheets.Append(New Sheet With {.Name = name, .SheetId = id, .Id = workbook.GetIdOfPart(part)})
        Return part
    End Function

    Private Shared Function PdfText(address As String, value As String) As Cell
        Return New Cell(New InlineString(New Text(value))) With {.CellReference = address, .DataType = CellValues.InlineString}
    End Function

    Private NotInheritable Class PdfWriteOnlyStream
        Inherits Stream

        Private ReadOnly _output As Stream

        Friend Sub New(output As Stream)
            _output = output
        End Sub

        Public Overrides ReadOnly Property CanRead As Boolean = False
        Public Overrides ReadOnly Property CanSeek As Boolean = False
        Public Overrides ReadOnly Property CanWrite As Boolean
            Get
                Return _output.CanWrite
            End Get
        End Property

        Public Overrides ReadOnly Property Length As Long
            Get
                Throw New NotSupportedException()
            End Get
        End Property

        Public Overrides Property Position As Long
            Get
                Throw New NotSupportedException()
            End Get
            Set(value As Long)
                Throw New NotSupportedException()
            End Set
        End Property

        Public Overrides Sub Flush()
            _output.Flush()
        End Sub

        Public Overrides Function Read(buffer As Byte(), offset As Integer, count As Integer) As Integer
            Throw New NotSupportedException()
        End Function

        Public Overrides Function Seek(offset As Long, origin As SeekOrigin) As Long
            Throw New NotSupportedException()
        End Function

        Public Overrides Sub SetLength(value As Long)
            Throw New NotSupportedException()
        End Sub

        Public Overrides Sub Write(buffer As Byte(), offset As Integer, count As Integer)
            _output.Write(buffer, offset, count)
        End Sub
    End Class

End Class
