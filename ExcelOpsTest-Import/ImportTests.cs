using System.Globalization;
using CompuMaster.Excel.ExcelOps;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NUnit.Framework;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;
using Cell = DocumentFormat.OpenXml.Spreadsheet.Cell;
using Sheet = DocumentFormat.OpenXml.Spreadsheet.Sheet;

namespace CompuMaster.Excel.ImportTests;

[TestFixture]
public class ImportTests
{
    private static MemoryStream CreateXls(Action<HSSFWorkbook> populate)
    {
        using var source = new HSSFWorkbook();
        populate(source);
        var stream = new MemoryStream();
        source.Write(stream, true);
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream Sample() => CreateXls(book =>
    {
        var sheet = book.CreateSheet("Données");
        var first = sheet.CreateRow(0);
        first.CreateCell(0).SetCellValue(10d);
        first.CreateCell(1).SetCellValue(32d);
        first.CreateCell(2).SetCellFormula("SUM(A1:B1)");
        first.CreateCell(3).SetCellValue(true);
        var row = sheet.CreateRow(3);
        row.CreateCell(0).SetCellValue(" 00123 € 日本語 ");
        row.CreateCell(1).SetCellErrorValue(7);
        var date = row.CreateCell(2);
        date.SetCellValue(new DateTime(2024, 2, 29));
        date.CellStyle = book.CreateCellStyle();
        date.CellStyle.DataFormat = book.CreateDataFormat().GetFormat("yyyy-mm-dd");
        sheet.AddMergedRegion(new CellRangeAddress(3, 3, 2, 3));
        book.CreateSheet("Second").CreateRow(0).CreateCell(0).SetCellFormula("Données!C1*2");
        book.SetSheetVisibility(1, SheetVisibility.VeryHidden);
        book.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
    });

    private static SpreadsheetDocument Save(WorkbookImportResult result)
    {
        var output = new MemoryStream();
        result.Workbook.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, false);
        output.Position = 0;
        var document = SpreadsheetDocument.Open(output, false);
        Assert.That(new OpenXmlValidator().Validate(document).Select(e => e.Description), Is.Empty);
        return document;
    }

    [TestCase(true)]
    [TestCase(false)]
    public void PreservesTypedCellsAndReportsFormulaScope(bool preserve)
    {
        using var input = Sample();
        using var result = preserve ? NpoiWorkbookImporter.ImportWorkbook(input)
            : ExcelDataReaderWorkbookImporter.ImportValues(input);
        Assert.That(input.CanRead, Is.True);
        input.Dispose();
        Assert.That(result.Report.WorksheetCount, Is.EqualTo(2));
        Assert.That(result.Report.FormulaCount, Is.EqualTo(preserve ? 2 : 0));
        Assert.That(result.Report.Issues.Any(i => i.Kind == WorkbookImportIssueKind.ValuesOnly), Is.EqualTo(!preserve));
        result.Workbook.WriteCellValue("Données", 6, 0, "Edited");
        using var doc = Save(result);
        var wb = doc.WorkbookPart!;
        var sheets = wb.Workbook!.Descendants<Sheet>().ToList();
        Assert.That(sheets[1].State!.Value, Is.EqualTo(SheetStateValues.VeryHidden));
        var sheet = ((WorksheetPart)wb.GetPartById(sheets[0].Id!)).Worksheet!;
        var cells = sheet.Descendants<Cell>().ToDictionary(c => c.CellReference!.Value!);
        Assert.That(cells["C1"].CellValue!.Text, Is.EqualTo("42"));
        Assert.That(cells["C1"].CellFormula?.Text, Is.EqualTo(preserve ? "SUM(A1:B1)" : null));
        Assert.That(cells["D1"].DataType!.Value, Is.EqualTo(CellValues.Boolean));
        Assert.That(cells["A4"].InnerText, Is.EqualTo(" 00123 € 日本語 "));
        Assert.That(cells["A7"].InnerText, Is.EqualTo("Edited"));
        Assert.That(cells["B4"].DataType!.Value, Is.EqualTo(CellValues.Error));
        Assert.That(cells["B4"].CellValue!.Text, Is.EqualTo("#DIV/0!"));
        Assert.That(cells["C4"].CellValue!.Text, Is.EqualTo("45351"));
        Assert.That(wb.WorkbookStylesPart!.Stylesheet!.Descendants<NumberingFormat>().Single().FormatCode!.Value, Is.EqualTo("yyyy-mm-dd"));
        Assert.That(sheet.Descendants<MergeCell>().Single().Reference!.Value, Is.EqualTo("C4:D4"));
        var second = ((WorksheetPart)wb.GetPartById(sheets[1].Id!)).Worksheet!.Descendants<Cell>().Single();
        Assert.That(second.CellValue!.Text, Is.EqualTo("84"));
    }

    // Only the external add-in token may change. The string and the nested DATE call must survive.
    [TestCase(false, 49, null, false)]
    [TestCase(true, 49, null, true)]
    [TestCase(true, 33, null, false)]
    [TestCase(true, 49, "fr-FR", false)]
    [TestCase(true, 41, "de-CH", true)]
    public void HonorsLanguageAndTranslationChoice(bool translate, int country, string? language, bool expected)
    {
        using var input = CreateXls(book =>
        {
            var row = book.CreateSheet("Quelle").CreateRow(0);
            row.CreateCell(0).SetCellFormula("EOMONTH(DATE(2024,2,1),0)&\"MONATSENDE(\"");
            book.Workbook.Records.OfType<ExternalNameRecord>().Single().Text = "MONATSENDE";
            var locale = book.Workbook.Records.OfType<CountryRecord>().Single();
            locale.DefaultCountry = locale.CurrentCountry = (short)country;
        });
        using var result = NpoiWorkbookImporter.ImportWorkbook(input, new NpoiImportOptions
        {
            TranslateKnownFunctionNames = translate,
            SourceFormulaCulture = language == null ? null : CultureInfo.GetCultureInfo(language)
        });
        using var doc = Save(result);
        var formula = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<CellFormula>().Single().Text;
        Assert.That(formula, Is.EqualTo((expected ? "EOMONTH" : "MONATSENDE") + "(DATE(2024,2,1),0)&\"MONATSENDE(\""));
        Assert.That(result.Report.TranslatedFormulaCount, Is.EqualTo(expected ? 1 : 0));
        var issue = result.Report.Issues.Single(i => i.Address == "A1");
        Assert.That(issue.SheetName, Is.EqualTo("Quelle"));
        Assert.That(issue.Kind, Is.EqualTo(expected ? WorkbookImportIssueKind.TranslatedFunction : WorkbookImportIssueKind.UnresolvedReference));
    }

    [Test]
    public void PreservesArrayAnchorAndDateSerial60()
    {
        using var input = CreateXls(book =>
        {
            var sheet = book.CreateSheet("Array");
            var date = sheet.CreateRow(0).CreateCell(0);
            date.SetCellValue(60d);
            date.CellStyle = book.CreateCellStyle();
            date.CellStyle.DataFormat = 14;
            sheet.SetArrayFormula("A1:A2*2", new CellRangeAddress(0, 1, 1, 1));
        });
        using var result = NpoiWorkbookImporter.ImportWorkbook(input);
        using var doc = Save(result);
        var sheet = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!;
        Assert.That(sheet.Descendants<CellFormula>().Single().Reference!.Value, Is.EqualTo("B1:B2"));
        Assert.That(sheet.Descendants<Cell>().First().CellValue!.Text, Is.EqualTo("60"));
    }

    [Test]
    public void ExcelDataReaderPreservesNegativeTimeSerialsAndCalendarDates()
    {
        double[] serials = { -2.25, -1, -0.125, -0.75, 0, 0.125, 1, 59, 61, 0.456789012345, 45234.123456789 };
        using var sample = CreateXls(book =>
        {
            var date = book.CreateCellStyle();
            date.DataFormat = book.CreateDataFormat().GetFormat("yyyy-mm-dd hh:mm:ss");
            var row = book.CreateSheet("Dates").CreateRow(0);
            for (int i = 0; i < serials.Length; i++)
            {
                var cell = row.CreateCell(i);
                cell.CellStyle = date;
                cell.SetCellValue(serials[i]);
            }
        });
        using var result = ExcelDataReaderWorkbookImporter.ImportValues(sample);
        using var doc = Save(result);
        var values = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>()
            .Select(c => double.Parse(c.CellValue!.Text, CultureInfo.InvariantCulture)).ToArray();
        // The reader rounds fractions to milliseconds before returning DateTime values.
        Assert.That(values, Is.EqualTo(serials).Within(1d / TimeSpan.FromDays(1).TotalMilliseconds));
    }

    [Test]
    public void ReadsBinaryXlsbValuesFromFile()
    {
        using var result = ExcelDataReaderWorkbookImporter.ImportValues(Path.Combine(TestContext.CurrentContext.TestDirectory, "WorkbookNoPassword.xlsb"));
        Assert.That(result.Report.FormulaCount, Is.Zero);
        using var doc = Save(result);
        Assert.That(doc.WorkbookPart!.WorksheetParts.First().Worksheet!.Descendants<Cell>().First().InnerText, Is.EqualTo("OK"));
    }

    [Test]
    public void DoesNotTranslateAUserDefinedNameOrText()
    {
        using var input = CreateXls(book =>
        {
            var row = book.CreateSheet("Custom").CreateRow(0);
            row.CreateCell(0).SetCellFormula("MONATSENDE(1,2)");
            row.CreateCell(1).SetCellValue("=EDATUM(1,2)");
        });
        using var result = NpoiWorkbookImporter.ImportWorkbook(input, new NpoiImportOptions
        {
            TranslateKnownFunctionNames = true,
            SourceFormulaCulture = CultureInfo.GetCultureInfo("de-DE")
        });
        using var doc = Save(result);
        var cells = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().ToList();
        Assert.That(cells[0].CellFormula!.Text, Is.EqualTo("MONATSENDE(1,2)"));
        Assert.That(cells[1].CellFormula, Is.Null);
        Assert.That(cells[1].InnerText, Is.EqualTo("=EDATUM(1,2)"));
        Assert.That(result.Report.TranslatedFormulaCount, Is.Zero);
        Assert.That(result.Report.HasFormulaWarnings, Is.True);
    }

    [Test]
    public void UnknownAddInIsPreservedWithItsAddress()
    {
        using var input = CreateXls(book =>
        {
            book.CreateSheet("Data").CreateRow(1).CreateCell(2).SetCellFormula("EDATE(1,2)");
            book.Workbook.Records.OfType<ExternalNameRecord>().Single().Text = "CUSTOMNAME";
        });
        using var result = NpoiWorkbookImporter.ImportWorkbook(input, new NpoiImportOptions
        {
            TranslateKnownFunctionNames = true,
            SourceFormulaCulture = CultureInfo.GetCultureInfo("de-DE")
        });
        var issue = result.Report.Issues.Single(i => i.Kind == WorkbookImportIssueKind.UnresolvedReference);
        Assert.That(issue.Address, Is.EqualTo("C2"));
        Assert.That(issue.OriginalFormula, Is.EqualTo("CUSTOMNAME(1,2)"));
        Assert.That(issue.ImportedFormula, Is.EqualTo(issue.OriginalFormula));
    }

    [TestCase("DATA.MESE", "EDATE")]
    [TestCase("FINE.MESE", "EOMONTH")]
    [TestCase("GIORNI.LAVORATIVI.TOT", "NETWORKDAYS")]
    public void TranslatesItalianAddInTokens(string alias, string function)
    {
        using var input = CreateXls(book =>
        {
            book.CreateSheet("Dati").CreateRow(0).CreateCell(0).SetCellFormula(function + "(1,2)");
            book.Workbook.Records.OfType<ExternalNameRecord>().Single().Text = alias;
            var locale = book.Workbook.Records.OfType<CountryRecord>().Single();
            locale.DefaultCountry = locale.CurrentCountry = 39;
        });
        using var result = NpoiWorkbookImporter.ImportWorkbook(input, new NpoiImportOptions { TranslateKnownFunctionNames = true });
        var issue = result.Report.Issues.Single(i => i.Kind == WorkbookImportIssueKind.TranslatedFunction);
        Assert.That(issue.OriginalFormula, Is.EqualTo(alias + "(1,2)"));
        Assert.That(issue.ImportedFormula, Is.EqualTo(function + "(1,2)"));
    }

    [Test]
    public void ReportsUnsupportedErrorTokenOnlyWithExplicitFallback()
    {
        using var input = CreateXls(book =>
        {
            var cell = book.CreateSheet("Source").CreateRow(0).CreateCell(1);
            cell.SetCellFormula("#N/A");
            cell.SetCellValue(8d);
        });
        // Substitute the BIFF error literal #GETTING_DATA, which HSSF cannot render.
        byte[] bytes = input.ToArray();
        int offset = bytes.AsSpan().IndexOf(new byte[] { 2, 0, 0x1c, 0x2a });
        Assert.That(offset, Is.GreaterThan(0));
        bytes[offset + 3] = 0x2b;
        using var stream = new MemoryStream(bytes);
        var exception = Assert.Throws<NotSupportedException>(() => NpoiWorkbookImporter.ImportWorkbook(stream));
        Assert.That(exception!.InnerException, Is.Not.Null);
        Assert.That(exception.Message, Does.Contain("Source!B1"));
        stream.Position = 0;
        using var result = NpoiWorkbookImporter.ImportWorkbook(stream, new NpoiImportOptions { AllowCachedValueFallback = true });
        Assert.That(result.Report.Issues.Single(i => i.Kind == WorkbookImportIssueKind.MissingFormula).Address, Is.EqualTo("B1"));
        Assert.That(result.Report.HasFormulaWarnings, Is.True);
        using var doc = Save(result);
        var output = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().Single();
        Assert.That(output.CellFormula, Is.Null);
        Assert.That(output.CellValue!.Text, Is.EqualTo("8"));
    }

    [TestCase(true)]
    [TestCase(false)]
    public void InvalidSheetNameReceivesAUniqueNameAndWarning(bool retainFormulas)
    {
        using var input = CreateXls(book =>
        {
            book.CreateSheet("Imported1").CreateRow(0).CreateCell(0).SetCellValue(4d);
            book.CreateSheet("BadSheet").CreateRow(0).CreateCell(0).SetCellValue(6d);
            book.GetSheetAt(0).GetRow(0).CreateCell(1).SetCellFormula("BadSheet!A1");
        });
        byte[] bytes = input.ToArray();
        int offset = bytes.AsSpan().IndexOf("BadSheet"u8);
        Assert.That(offset, Is.GreaterThan(0));
        bytes[offset] = (byte)']';
        using var stream = new MemoryStream(bytes);
        using var result = retainFormulas ? NpoiWorkbookImporter.ImportWorkbook(stream)
            : ExcelDataReaderWorkbookImporter.ImportValues(stream);
        Assert.That(result.Report.Issues.Single(i => i.Kind == WorkbookImportIssueKind.RenamedSheet).SheetName, Is.EqualTo("]adSheet"));
        using var doc = Save(result);
        Assert.That(doc.WorkbookPart!.Workbook!.Descendants<Sheet>().Last().Name!.Value, Is.EqualTo("Imported2"));
        if (retainFormulas)
            Assert.That(doc.WorkbookPart.WorksheetParts.SelectMany(p => p.Worksheet!.Descendants<CellFormula>()).Single().Text, Is.EqualTo("Imported2!A1"));
    }

    [Test]
    public void BothEnginesUseUnsignedNumerics()
    {
        Assert.That(typeof(MathNet.Numerics.SpecialFunctions).Assembly.GetName().GetPublicKeyToken(), Is.Null.Or.Empty);
        using var book = new HSSFWorkbook();
        var sheet = book.CreateSheet("Matrix");
        var first = sheet.CreateRow(0);
        first.CreateCell(0).SetCellValue(1d);
        first.CreateCell(1).SetCellValue(2d);
        var second = sheet.CreateRow(1);
        second.CreateCell(0).SetCellValue(3d);
        second.CreateCell(1).SetCellValue(4d);
        var determinant = first.CreateCell(2);
        determinant.SetCellFormula("MDETERM(A1:B2)");
        Assert.That(book.GetCreationHelper().CreateFormulaEvaluator().Evaluate(determinant).NumberValue,
            Is.EqualTo(-2d).Within(1e-10));

        using var xml = new OpenXmlExcelDataOperations(null, OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite) { DisableCalculationEngine = false });
        xml.WriteCellFormula("Sheet1", 0, 0, "BESSELK(681,2)", true);
        Assert.That(xml.LookupCellValueAsObject("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly),
            Is.EqualTo(8.475e-298).Within(1e-301));
    }

    [Test]
    public void EmbeddedQuotesInArrayValuesAreEscapedOnlyOnce()
    {
        const string expression = "INDEX({\"a,b\",\"c;d\";\"e\",\"He said \"\"yes\"\"\"},2,2)";
        using var sample = CreateXls(book =>
            book.CreateSheet("Data").CreateRow(0).CreateCell(0).SetCellFormula(expression));
        using var result = NpoiWorkbookImporter.ImportWorkbook(sample);
        using var doc = Save(result);
        var formula = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<CellFormula>().Single();
        Assert.That(formula.Text, Is.EqualTo(expression));
        Assert.That(result.Report.TranslatedFormulaCount, Is.Zero);
    }

#if NET10_0_OR_GREATER
    [TestCase(true)]
    [TestCase(false)]
    public async Task ExternalWorkbookFormulasRequireExplicitFallback(bool npoi)
    {
        using var sample = CreateXls(book =>
        {
            using var linked = new HSSFWorkbook();
            linked.CreateSheet("Remote").CreateRow(0).CreateCell(0).SetCellValue(10d);
            book.LinkExternalWorkbook("Remote.xls", linked);
            var row = book.CreateSheet("Local").CreateRow(0);
            row.CreateCell(0).SetCellFormula("'[Remote.xls]Remote'!A1");
            row.GetCell(0).SetCellValue(10d);
            row.CreateCell(1).SetCellFormula("LEN(\"[Remote.xls]Remote!A1\")");
        });
        if (npoi)
            Assert.Throws<NotSupportedException>(() => NpoiWorkbookImporter.ImportWorkbook(sample));
        else
            Assert.ThrowsAsync<NotSupportedException>(async () => await CellwrightWorkbookImporter.ImportWorkbookAsync(sample));
        sample.Position = 0;
        using var result = npoi
            ? NpoiWorkbookImporter.ImportWorkbook(sample, new NpoiImportOptions { AllowCachedValueFallback = true })
            : await CellwrightWorkbookImporter.ImportWorkbookAsync(sample, new CellwrightImportOptions { AllowCachedValueFallback = true });
        Assert.That(result.Report.FormulaCount, Is.EqualTo(1));
        Assert.That(result.Report.Issues.Single(i => i.Kind == WorkbookImportIssueKind.MissingFormula).Address, Is.EqualTo("A1"));
        using var doc = Save(result);
        var cells = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().ToList();
        Assert.That(cells[0].CellValue!.Text, Is.EqualTo("10"));
        Assert.That(cells[1].CellFormula!.Text, Is.EqualTo("LEN(\"[Remote.xls]Remote!A1\")"));
    }

    [Test]
    public async Task CellwrightRejectsEmptyArrayConstantsUnlessCachedFallbackIsEnabled()
    {
        using var sample = CreateXls(book =>
        {
            var row = book.CreateSheet("Arrays").CreateRow(0);
            row.CreateCell(0).SetCellFormula("SUM({1,2})");
            row.GetCell(0).SetCellValue(3d);
            row.CreateCell(1).SetCellFormula("LEN(\"{}\")");
            row.GetCell(1).SetCellValue(2d);
        });
        var error = Assert.ThrowsAsync<NotSupportedException>(async () =>
            await CellwrightWorkbookImporter.ImportWorkbookAsync(sample));
        Assert.That(error!.Message, Does.Contain("Arrays!A1"));
        sample.Position = 0;
        using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync(sample,
            new CellwrightImportOptions { AllowCachedValueFallback = true });
        Assert.That(result.Report.FormulaCount, Is.EqualTo(1));
        Assert.That(result.Report.Issues.Single(i => i.Kind == WorkbookImportIssueKind.MissingFormula).Address, Is.EqualTo("A1"));
        using var doc = Save(result);
        var cells = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().ToList();
        Assert.That(cells[0].CellFormula, Is.Null);
        Assert.That(cells[0].CellValue!.Text, Is.EqualTo("3"));
        Assert.That(cells[1].CellFormula!.Text, Is.EqualTo("LEN(\"{}\")"));
    }

    [Test]
    public async Task CellwrightReportsAndRemovesInvalidZeroFontSizes()
    {
        using var sample = CreateXls(book =>
        {
            var cell = book.CreateSheet("Data").CreateRow(0).CreateCell(0);
            cell.SetCellValue("Example");
            var font = book.CreateFont();
            font.FontHeightInPoints = 0;
            cell.CellStyle = book.CreateCellStyle();
            cell.CellStyle.SetFont(font);
        });
        using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync(sample);
        Assert.That(result.Report.Issues.Any(i => i.Kind == WorkbookImportIssueKind.RepairedFormatting), Is.True);
        Assert.That(result.Report.Issues.Any(i => i.Kind == WorkbookImportIssueKind.InvalidOutput), Is.False);
        using var doc = Save(result);
        var sizes = doc.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Descendants<FontSize>();
        Assert.That(sizes.Any(size => size.Val!.Value == 0), Is.False);
    }

    [Test]
    public async Task CellwrightReturnsAnIndependentEditableWorkbook()
    {
        using var sample = Sample();
        using var input = new MemoryStream();
        input.WriteByte(0);
        sample.CopyTo(input);
        input.Position = 1;
        using var result = await CellwrightWorkbookImporter.ImportWorkbookAsync(input);
        Assert.That(input.CanRead, Is.True);
        input.Dispose();
        Assert.That(result.Report.FormulaCount, Is.EqualTo(2));
        Assert.That(result.Report.WorksheetCount, Is.EqualTo(2));
        Assert.That(result.Report.Issues.Any(i => i.Kind == WorkbookImportIssueKind.UnverifiedFormulas), Is.True);
        Assert.That(result.Report.Issues.Any(i => i.Kind == WorkbookImportIssueKind.InvalidOutput), Is.False);
        result.Workbook.WriteCellValue("Données", 6, 0, "Edited");
        using var doc = Save(result);
        var wb = doc.WorkbookPart!;
        var first = wb.Workbook!.Descendants<Sheet>().First();
        var sheet = ((WorksheetPart)wb.GetPartById(first.Id!)).Worksheet!;
        Assert.That(sheet.Descendants<CellFormula>().Single().Text, Is.EqualTo("SUM(A1:B1)"));
        Assert.That(sheet.Descendants<MergeCell>().Single().Reference!.Value, Is.EqualTo("C4:D4"));
        Assert.That(sheet.Descendants<Cell>().Single(c => c.CellReference == "A7").InnerText, Is.EqualTo("Edited"));
    }

    [Test]
    public void CellwrightHonorsCancellationAndLeavesInputOpen()
    {
        using var input = Sample();
        Assert.CatchAsync<OperationCanceledException>(async () =>
            await CellwrightWorkbookImporter.ImportWorkbookAsync(input, new CancellationToken(true)));
        Assert.That(input.CanRead, Is.True);
        Assert.That(input.Position, Is.Zero);
    }
#endif
}
