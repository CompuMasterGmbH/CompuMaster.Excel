using System.Globalization;
using CompuMaster.Excel.ExcelOps;
using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;
using NUnit.Framework;

namespace CompuMaster.Excel.ImportTests;

[TestFixture]
public class BiffAliasTests
{
    // Displaying a function name must neither invoke it nor change the stored formula.
    [TestCase("FORECAST.ETS", "PROGNOSE.ETS")]
    [TestCase("FORECAST.ETS.CONFINT", "PROGNOSE.ETS.KONFINT")]
    [TestCase("FORECAST.ETS.SEASONALITY", "PROGNOSE.ETS.SAISONALITÄT")]
    [TestCase("FORECAST.ETS.STAT", "PROGNOSE.ETS.STAT")]
    [TestCase("CUBEKPIMEMBER", "CUBEKPIELEMENT")]
    [TestCase("CUBEMEMBER", "CUBEELEMENT")]
    [TestCase("CUBEMEMBERPROPERTY", "CUBEELEMENTEIGENSCHAFT")]
    [TestCase("CUBERANKEDMEMBER", "CUBERANGELEMENT")]
    [TestCase("CUBESET", "CUBEMENGE")]
    [TestCase("CUBESETCOUNT", "CUBEMENGENANZAHL")]
    [TestCase("CUBEVALUE", "CUBEWERT")]
    [TestCase("DETECTLANGUAGE", "SPRACHEERKENNEN")]
    [TestCase("IMAGE", "BILD")]
    [TestCase("STOCKHISTORY", "BÖRSENHISTORIE")]
    [TestCase("TRANSLATE", "ÜBERSETZEN")]
    [TestCase("WEBSERVICE", "WEBDIENST")]
    public void DisplaysGermanNameWithoutEvaluatingTheFunction(string name, string local)
    {
        using var workbook = new OpenXmlExcelDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
            {
                DisableCalculationEngine = false,
                FormulaEvaluationCulture = CultureInfo.GetCultureInfo("de-DE")
            });
        string input = $"IF(FALSE,{name}(1),0)";
        workbook.WriteCellFormula("Sheet1", 0, 0, input, false);
        workbook.WriteCellFormula("Sheet1", 0, 1, "FORMULATEXT(A1)", false);
        Assert.That(workbook.LookupCellValueAsObject("Sheet1", 0, 1, FormulaCalculationMode.CalculateIfMissing),
            Is.EqualTo($"=WENN(FALSCH;{local}(1);0)"));
        Assert.That(workbook.LookupCellFormula("Sheet1", 0, 0), Is.EqualTo(input));
    }

    private static IEnumerable<TestCaseData> Translations()
    {
        foreach (var line in File.ReadLines(Path.Combine(TestContext.CurrentContext.TestDirectory, "BiffAddInNames.tsv")))
        {
            var fields = line.Split('\t');
            yield return new TestCaseData(fields[0], fields[1], fields[2]);
        }
    }

    // Exercise every promoted alias as an external add-in token without translating the same literal text.
    [TestCaseSource(nameof(Translations))]
    public void RewritesOnlyTheNamedAddIn(string language, string invariant, string local)
    {
        using var input = new MemoryStream();
        using (var book = new HSSFWorkbook())
        {
            var cell = book.CreateSheet("Data").CreateRow(0).CreateCell(0);
            cell.SetCellFormula($"EDATE(1,2)&\"{local}\"");
            book.Workbook.Records.OfType<ExternalNameRecord>().Single().Text = local;
            book.Write(input, true);
        }
        input.Position = 0;
        using var result = NpoiWorkbookImporter.ImportWorkbook(input, new NpoiImportOptions
        {
            TranslateKnownFunctionNames = true,
            SourceFormulaCulture = CultureInfo.GetCultureInfo(language)
        });
        var issue = result.Report.Issues.Single(i => i.Kind == WorkbookImportIssueKind.TranslatedFunction);
        Assert.That(issue.ImportedFormula, Is.EqualTo($"{invariant}(1,2)&\"{local}\""));
    }
}
