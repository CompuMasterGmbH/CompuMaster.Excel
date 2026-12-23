Imports System.Globalization
Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports SpreadsheetDocumentType = DocumentFormat.OpenXml.SpreadsheetDocumentType
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports NUnit.Framework
Imports UglyToad.PdfPig
Imports PdfPage = UglyToad.PdfPig.Content.Page

Partial Public Class OpenXmlPdfExportTest

    ' A long report exposes drift across breaks. The short cases isolate header scaling and fixed zoom.
    <TestCase(True, True, 717, 16, 45)>
    <TestCase(True, False, 33, 16, 3)>
    <TestCase(False, True, 31, 15, 3)>
    Public Sub ExportPdf_RepeatsTitlesAndKeepsEveryPrintedRow(fit As Boolean, scaleHeader As Boolean,
                                                             count As Integer, rowsPerPage As Integer, pages As Integer)
        If fit AndAlso Not {"Helvetica", "Arial", "Liberation Sans"}.Any(AddressOf HasPrintFont) Then
            Assert.Ignore("The fit-to-width reference needs Helvetica or a supported metric substitute.")
        End If
        Using source As New MemoryStream(), output As New MemoryStream()
            WriteReportWorkbook(source, count, fit, scaleHeader)
            Using workbook = OpenPdfBook(source)
                workbook.ExportSheetToPdfStream("Inventory", output, New ExcelPdfExportOptions With {.Culture = CultureInfo.InvariantCulture})
            End Using
            Using pdf = PdfDocument.Open(output.ToArray())
                Assert.That(pdf.NumberOfPages, [Is].EqualTo(pages))
                For number = 1 To pages
                    Dim page = pdf.GetPage(number)
                    Dim words = page.GetWords().ToArray()
                    Dim label = $"page {number}"
                    Dim first = (number - 1) * rowsPerPage + 1
                    Dim expected = Enumerable.Range(first, Math.Min(rowsPerPage, count - first + 1)).Select(AddressOf ItemLabel)
                    Dim items = words.Where(Function(word) word.Text.StartsWith("Item", StringComparison.Ordinal)).
                        OrderByDescending(Function(word) word.BoundingBox.Bottom).ToArray()
                    Assert.That(items.Select(Function(word) word.Text), [Is].EqualTo(expected), label)
                    Assert.That(words.Select(Function(word) word.Text), Does.Not.Contain("Hidden"), label)
                    Assert.That(words.Count(Function(word) word.Text = "Code"), [Is].EqualTo(1), label)
                    Assert.That(words.Count(Function(word) word.Text = "Quantity"), [Is].EqualTo(1), label)
                    Dim header = words.Single(Function(word) word.Text = "Inventory").Letters(0)
                    Dim pageField = FormattableString.Invariant($"{number}/{pages}")
                    Dim footer = words.Single(Function(word) word.Text = pageField).Letters(0)
                    Dim scale = If(scaleHeader, 0.74, 1.0)
                    Assert.That(header.PointSize, [Is].EqualTo(28 * scale).Within(0.06), label)
                    Assert.That(footer.PointSize, [Is].EqualTo(10 * scale).Within(0.06), label)
                    If fit Then
                        Assert.That(header.FontName, Does.Contain("Bold").IgnoreCase, label)
                        Assert.That(footer.FontName, Does.Not.Contain("Bold").IgnoreCase, label)
                    End If
                    Assert.That(items.First().Letters(0).PointSize, [Is].EqualTo(7.4).Within(0.06), label)
                    If items.Length > 1 Then
                        Assert.That(items(0).BoundingBox.Bottom - items(1).BoundingBox.Bottom,
                                    [Is].EqualTo(If(fit, 25.8, 26.64)).Within(0.1), label)
                    End If
                    AssertReportGrid(page, items.Length, label)
                Next
            End Using
        End Using
    End Sub

    ' An intentionally different edge between two empty spacers must survive in either drawing order.
    <TestCase("D1", False, 0.96)>
    <TestCase("D1", True, 2.25)>
    <TestCase("E1", True, 2.25)>
    Public Sub ExportPdf_KeepsDistinctSpacerBorders(address As String, thick As Boolean, stroke As Double)
        Using source As New MemoryStream(), output As New MemoryStream()
            WriteReportWorkbook(source, 1, fit:=False, scaleHeader:=True)
            Using document = SpreadsheetDocument.Open(source, True)
                Dim styles = document.WorkbookPart.WorkbookStylesPart.Stylesheet
                Dim border = DirectCast(styles.Borders.Elements(Of Border)().ElementAt(1).CloneNode(True), Border)
                Dim edge As BorderPropertiesType = If(address = "D1", DirectCast(border.RightBorder, BorderPropertiesType), border.LeftBorder)
                edge.Style = If(thick, BorderStyleValues.Thick, BorderStyleValues.Thin)
                edge.Color = New Color With {.Rgb = "FFCC3300"}
                styles.Borders.Append(border)
                styles.CellFormats.Append(New CellFormat With {.FormatId = 0UI, .BorderId = 2UI, .ApplyBorder = True})
                Dim sheet = document.WorkbookPart.WorksheetParts.Single().Worksheet
                sheet.Descendants(Of Cell)().Single(Function(cell) cell.CellReference.Value = address).StyleIndex = 3UI
            End Using
            source.Position = 0
            Using workbook = OpenPdfBook(source)
                workbook.ExportSheetToPdfStream("Inventory", output)
            End Using
            Using pdf = PdfDocument.Open(output.ToArray())
                Dim page = pdf.GetPage(1)
                Dim y = page.Height - 100
                Dim lines = page.Paths.Where(Function(path) path.IsStroked AndAlso path.GetBoundingRectangle().Value.Bottom < y AndAlso
                                                path.GetBoundingRectangle().Value.Top > y).
                    OrderBy(Function(path) path.GetBoundingRectangle().Value.Left).ToArray()
                Assert.That(lines.Length, [Is].EqualTo(7))
                Assert.That(lines(3).LineWidth, [Is].EqualTo(stroke).Within(0.01))
                Assert.That(lines(3).StrokeColor.ToRGBValues().Item1, [Is].EqualTo(0.8).Within(0.01))
            End Using
        End Using
    End Sub

    Private Shared Function HasPrintFont(family As String) As Boolean
        Using face = SkiaSharp.SKFontManager.Default.MatchFamily(family, SkiaSharp.SKFontStyle.Normal)
            Return String.Equals(face?.FamilyName, family, StringComparison.OrdinalIgnoreCase)
        End Using
    End Function

    Private Shared Function ItemLabel(index As Integer) As String
        Return "Item" & index.ToString("D4", CultureInfo.InvariantCulture)
    End Function

    Private Shared Sub AssertReportGrid(page As PdfPage, count As Integer, label As String)
        Dim lines = page.Paths.Where(Function(path) path.IsStroked).Select(Function(path) path.GetBoundingRectangle().Value).ToArray()
        ' Count distinct positions. At a repeated title the two clips meet at the same coordinate.
        Dim horizontal = lines.Where(Function(box) box.Left < 70 AndAlso box.Right > 70).
            Select(Function(box) Math.Round(box.Bottom, 2)).Distinct().OrderByDescending(Function(y) y).ToArray()
        Assert.That(horizontal.Length, [Is].EqualTo(count + 2), label & " horizontal borders")
        Assert.That(page.Height - horizontal.First(), [Is].EqualTo(90 + 0.96 * 0.74 / 2).Within(0.02), label & " top border")
        Dim firstRow = (horizontal(1) + horizontal(2)) / 2
        Dim vertical = lines.Where(Function(box) box.Bottom < firstRow AndAlso box.Top > firstRow).ToArray()
        Assert.That(vertical.Length, [Is].EqualTo(5), label & " four visible columns and a single spacer rule")
    End Sub

    ' Generate all cells from counters. Two hidden rows and a hidden column must consume no print space.
    Friend Shared Sub WriteReportWorkbook(output As Stream, count As Integer, fit As Boolean, scaleHeader As Boolean)
        Using document = SpreadsheetDocument.Create(output, SpreadsheetDocumentType.Workbook)
            Dim workbook = document.AddWorkbookPart()
            workbook.Workbook = New Workbook(New Sheets())
            Dim border As New Border(
                New LeftBorder(New Color With {.Indexed = 10UI}) With {.Style = BorderStyleValues.Thin},
                New RightBorder(New Color With {.Indexed = 10UI}) With {.Style = BorderStyleValues.Thin},
                New TopBorder(New Color With {.Indexed = 10UI}) With {.Style = BorderStyleValues.Thin},
                New BottomBorder(New Color With {.Indexed = 10UI}) With {.Style = BorderStyleValues.Thin})
            Dim palette As New IndexedColors()
            For index = 0 To 10
                palette.Append(New RgbColor With {.Rgb = If(index = 10, "FF808080", "FF000000")})
            Next
            workbook.AddNewPart(Of WorkbookStylesPart)().Stylesheet = New Stylesheet(
                New Fonts(New Font(New FontSize With {.Val = 10}, New FontName With {.Val = "Helvetica"})),
                New Fills(New Fill(New PatternFill With {.PatternType = PatternValues.None}),
                          New Fill(New PatternFill With {.PatternType = PatternValues.Gray125}),
                          New Fill(New PatternFill(New ForegroundColor With {.Rgb = "FFE1ECF5"}) With {.PatternType = PatternValues.Solid})),
                New Borders(New Border(), border), New CellStyleFormats(New CellFormat()),
                New CellFormats(New CellFormat With {.FormatId = 0UI},
                                New CellFormat With {.FormatId = 0UI, .BorderId = 1UI, .ApplyBorder = True},
                                New CellFormat With {.FormatId = 0UI, .BorderId = 1UI, .ApplyBorder = True, .FillId = 2UI, .ApplyFill = True}),
                New CellStyles(New CellStyle With {.Name = "Normal", .FormatId = 0UI, .BuiltinId = 0UI}), New Colors(palette))
            Dim sheet = AddPdfSheet(workbook, 1UI, "Inventory").Worksheet
            sheet.AddChild(New SheetProperties(New PageSetupProperties With {.FitToPage = fit}))
            sheet.GetFirstChild(Of SheetFormatProperties)().DefaultRowHeight = 36
            sheet.AddChild(New Columns(
                New Column With {.Min = 1UI, .Max = 2UI, .Width = 46.7109375, .CustomWidth = True},
                New Column With {.Min = 3UI, .Max = 3UI, .Width = 20, .CustomWidth = True, .Hidden = True},
                New Column With {.Min = 4UI, .Max = 5UI, .Width = 0.140625, .CustomWidth = True},
                New Column With {.Min = 6UI, .Max = 7UI, .Width = 46.7109375, .CustomWidth = True}))
            Dim data = sheet.GetFirstChild(Of SheetData)()
            Dim visible = 0
            Dim number = 1
            While visible <= count
                Dim suffix = number.ToString(CultureInfo.InvariantCulture)
                Dim hidden = number = 2 OrElse number = 19
                Dim row As New Row With {.RowIndex = CUInt(number), .Height = 36, .CustomHeight = True, .Hidden = hidden}
                Dim token = If(number = 1, "Code", If(hidden, "Hidden", ItemLabel(visible)))
                row.Append(PdfText("A" & suffix, token), New Cell With {.CellReference = "B" & suffix}, PdfText("C" & suffix, "Hidden"),
                           New Cell With {.CellReference = "D" & suffix}, New Cell With {.CellReference = "E" & suffix},
                           New Cell With {.CellReference = "F" & suffix}, If(number = 1, PdfText("G1", "Quantity"), New Cell With {.CellReference = "G" & suffix}))
                For Each entry In row.Elements(Of Cell)()
                    entry.StyleIndex = If(visible Mod 2 = 0, 2UI, 1UI)
                Next
                data.Append(row)
                If Not hidden Then visible += 1
                number += 1
            End While
            sheet.Append(New PageMargins With {.Left = 0.5, .Right = 0.5, .Top = 1.25, .Bottom = 60 / 72.0, .Header = 0.25, .Footer = 0.25},
                         New PageSetup With {.PaperSize = 9UI, .Orientation = OrientationValues.Landscape, .Scale = If(fit, 100UI, 74UI), .FitToWidth = 1UI, .FitToHeight = 0UI},
                         New HeaderFooter(New OddHeader("&L&""Helvetica,Fett""&28&A"), New OddFooter("&LReport&R&P/&N")) With {.ScaleWithDoc = scaleHeader})
            workbook.Workbook.Append(New DefinedNames(New DefinedName("Inventory!$1:$1") With {.Name = "_xlnm.Print_Titles", .LocalSheetId = 0UI}))
        End Using
        output.Position = 0
    End Sub
End Class
