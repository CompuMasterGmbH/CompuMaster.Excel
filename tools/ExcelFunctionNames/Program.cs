using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using CompuMaster.Excel.ExcelOps;
using Microsoft.VisualBasic.FileIO;
using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;
using NPOI.SS.Formula.PTG;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

internal static class Program
{
    private static readonly UTF8Encoding Utf8 = new(true);

    private static readonly Regex InnerCall = new(@"^=[^(]+\([^,;]+[,;]\s*@?([\p{L}\p{M}\p{Nd}_.]+)\(");

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length is < 2 or > 3 || (args.Length == 3 && args[2] != "--temporary-ui"))
        {
            Console.Error.WriteLine("Usage: ExcelFunctionNames <expected UI culture> <new output directory> [--temporary-ui]");
            return 2;
        }
        var culture = CultureInfo.GetCultureInfo(args[0]);
        var dir = Path.GetFullPath(args[1]);
        if (Directory.Exists(dir)) throw new IOException("Use a new output directory for each run.");
        var catalog = Csv("excel-function-catalog.csv").Select(row => row[0]).ToArray();
        var arity = Csv("excel-function-variants.csv").GroupBy(row => row[0])
            .ToDictionary(g => g.Key, g => g.Min(row => int.Parse(row[2], CultureInfo.InvariantCulture)));
        var cases = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "AddInCases.tsv"))
            .Select(line => line.Split('\t')).ToDictionary(row => row[0], row => row[1]);
        if (cases.Keys.Except(catalog).Any()) throw new InvalidDataException("Unknown function in the add-in cases.");
        Directory.CreateDirectory(dir);
        dynamic app = ExcelStartup.Start(culture, args.Length == 3);
        try
        {
            int language = app.LanguageSettings.LanguageID[2];
            if (language != culture.LCID)
                throw new InvalidOperationException($"Expected UI {culture.LCID}, Excel reports {language}. Check the Office display language.");
            app.Visible = false;
            app.DisplayAlerts = false;
            app.AutomationSecurity = 3;
            app.EnableEvents = false;
            string metadata = $"Excel {app.Version} build {app.Build}, UI {language} ({culture.Name})";
            Console.WriteLine(metadata);
            var display = new Dictionary<string, string>();
            var gaps = new List<string>();
            dynamic book = app.Workbooks.Add(-4167);
            try
            {
                app.Calculation = -4135;
                app.CalculateBeforeSave = false;
                dynamic sheet = book.Worksheets[1];
                for (int i = 0; i < catalog.Length; i++)
                {
                    var name = catalog[i];
                    var formula = Probe(name, arity);
                    if (formula == null) { gaps.Add(name + "\tno safe probe"); continue; }
                    dynamic cell = sheet.Cells[i + 1, 1];
                    try
                    {
                        cell.Formula = formula;
                        // The inner call follows the first argument of IF, regardless of the list separator.
                        string local = cell.FormulaLocal;
                        var match = InnerCall.Match(local);
                        if (!match.Success || match.Groups[1].Value.StartsWith("_", StringComparison.Ordinal))
                            gaps.Add(name + "\tunrecognized display syntax");
                        else display.Add(name, match.Groups[1].Value);
                    }
                    catch (COMException ex) { gaps.Add($"{name}\tExcel rejected probe 0x{ex.HResult:X8}"); }
                }
                SaveBoth(book, dir, "catalog");
                // The extra display probes must never enter a saved workbook or a calculation.
                // Use an empty, disconnected workbook and inert arguments only.
                InspectDisplayOnly(app, display, gaps);
                Write(dir, "display.tsv", display.Select(p => $"{p.Key}\t{p.Value}"));
                Write(dir, "display-changes.tsv", display.Where(p => p.Key != p.Value).Select(p => $"{p.Key}\t{p.Value}"));
                Write(dir, "gaps.tsv", gaps);
            }
            finally { book.Close(false); }
            var aliases = Inspect(Path.Combine(dir, "catalog.xls"), catalog, out var country);
            Write(dir, "storage.tsv", aliases.Select(p => $"{p.Key}\t{p.Value}"));
            var differences = aliases.Where(p => p.Key != p.Value).ToArray();
            if (differences.GroupBy(p => p.Value, StringComparer.OrdinalIgnoreCase).Any(g => g.Count() > 1))
                throw new InvalidDataException("Ambiguous localized add-in names.");
            Write(dir, "aliases.tsv", differences.Select(p => $"{culture.TwoLetterISOLanguageName}\t{p.Key}\t{p.Value}"));
            Console.WriteLine($"{display.Count} display names, {gaps.Count} gaps, {aliases.Count} BIFF add-in names, {differences.Length} localized");
            Write(dir, "run.txt", new[] { metadata, country });
            var missing = aliases.Keys.Except(cases.Keys).ToArray();
            Write(dir, "missing-cases.tsv", missing);
            int errors = CheckRoundTrip(app, dir, culture, cases);
            Console.WriteLine($"{cases.Count} recalculation cases, {errors} failures, {missing.Length} missing cases");
            return errors == 0 && missing.Length == 0 ? 0 : 1;
        }
        finally
        {
            app.Quit();
            Marshal.FinalReleaseComObject(app);
        }
    }

    private static IEnumerable<string[]> Csv(string file)
    {
        using var parser = new TextFieldParser(Path.Combine(AppContext.BaseDirectory, file));
        parser.SetDelimiters(",");
        parser.ReadFields();
        while (!parser.EndOfData) yield return parser.ReadFields()!;
    }

    private static string? Probe(string name, Dictionary<string, int> arity)
    {
        // Use only known signatures and an inactive expression. Do not invoke add-ins or external services.
        if (name is "FORECAST.ETS" or "FORECAST.ETS.CONFINT" or "FORECAST.ETS.STAT")
            return $"=IF(FALSE,{name}(3,B1:B2,C1:C2),0)";
        if (name == "FORECAST.ETS.SEASONALITY") return "=IF(FALSE,FORECAST.ETS.SEASONALITY(B1:B2,C1:C2),0)";
        if (name == "HYPERLINK") return "=IF(FALSE,HYPERLINK(\"#B1\"),0)";
        if (!Regex.IsMatch(name, @"^[A-Z][A-Z0-9.]*$") || !arity.TryGetValue(name, out int n) || n is < 0 or > 30 ||
            name is "CALL" or "REGISTER.ID" or "RTD" or "WEBSERVICE" or "IMAGE" or "STOCKHISTORY"
                or "TRANSLATE" or "DETECTLANGUAGE" || name.StartsWith("CUBE", StringComparison.Ordinal)) return null;
        string arguments = name switch
        {
            "LET" => "item,1,item",
            "RANK" or "RANK.EQ" or "RANK.AVG" or "SUBTOTAL" => "1,B1:B2",
            "DAVERAGE" or "DCOUNT" or "DCOUNTA" or "DGET" or "DMAX" or "DMIN" or "DPRODUCT" or
            "DSTDEV" or "DSTDEVP" or "DSUM" or "DVAR" or "DVARP" => "B1:B2,1,C1:C2",
            "OFFSET" => "B1,1,1",
            "MINIFS" or "MAXIFS" or "AVERAGEIFS" or "SUMIFS" => "B1:B2,B1:B2,1",
            "COUNTIFS" or "COUNTIF" or "AVERAGEIF" or "SUMIF" => "B1:B2,1",
            "AREAS" or "COUNTBLANK" or "FORMULATEXT" or "ISFORMULA" or "PHONETIC" => "B1",
            _ => string.Join(",", Enumerable.Repeat("1", n))
        };
        return $"=IF(FALSE,{name}({arguments}),0)";
    }

    private static void InspectDisplayOnly(dynamic app, Dictionary<string, string> display, List<string> gaps)
    {
        dynamic scratch = app.Workbooks.Add(-4167);
        try
        {
            app.Calculation = -4135;
            dynamic cell = scratch.Worksheets[1].Range["A1"];
            foreach (var gap in gaps.ToArray())
            {
                string name = gap.Split('\t')[0];
                string? args = name switch
                {
                    "CUBESETCOUNT" or "IMAGE" or "TRANSLATE" or "DETECTLANGUAGE" or "WEBSERVICE" => "\"\"",
                    "CUBEMEMBER" or "CUBESET" or "CUBEVALUE" => "\"\",\"\"",
                    "CUBEKPIMEMBER" or "CUBERANKEDMEMBER" => "\"\",\"\",1",
                    "CUBEMEMBERPROPERTY" or "RTD" => "\"\",\"\",\"\"",
                    "STOCKHISTORY" => "\"\",1",
                    _ => null
                };
                if (args == null) continue;
                try
                {
                    cell.Formula = $"=IF(FALSE,{name}({args}),0)";
                    string local = cell.FormulaLocal;
                    var match = InnerCall.Match(local);
                    if (!match.Success || match.Groups[1].Value.StartsWith("_", StringComparison.Ordinal)) continue;
                    display.Add(name, match.Groups[1].Value);
                    gaps.Remove(gap);
                }
                catch (COMException) { /* Leave unavailable functions in gaps.tsv. */ }
            }
        }
        finally { scratch.Close(false); }
    }

    private static void SaveBoth(dynamic book, string dir, string stem)
    {
        book.SaveAs(Path.Combine(dir, stem + ".xlsx"), 51);
        book.CheckCompatibility = false;
        book.SaveAs(Path.Combine(dir, stem + ".xls"), 56);
    }

    private static void Write(string dir, string file, IEnumerable<string> lines) =>
        File.WriteAllLines(Path.Combine(dir, file), lines, Utf8);

    private static Dictionary<string, string> Inspect(string path, string[] names, out string country)
    {
        using var stream = File.OpenRead(path);
        using var book = new HSSFWorkbook(stream, false);
        var records = book.Workbook.Records;
        var locale = records.OfType<CountryRecord>().FirstOrDefault();
        country = $"BIFF default/current country {locale?.DefaultCountry}/{locale?.CurrentCountry}";
        var books = records.OfType<SupBookRecord>().ToArray();
        var addIns = new HashSet<int>();
        int index = 0;
        foreach (var group in records.OfType<ExternSheetRecord>())
            for (int i = 0; i < group.NumOfRefs; i++, index++)
            {
                int b = group.GetExtbookIndexFromRefIndex(i);
                if (b >= 0 && b < books.Length && books[b].IsAddInFunctions) addIns.Add(index);
            }
        var evaluator = HSSFEvaluationWorkbook.Create(book);
        var aliases = new Dictionary<string, string>();
        for (int i = 0; i < names.Length; i++)
        {
            if (book.GetSheetAt(0).GetRow(i)?.GetCell(0) is not HSSFCell cell ||
                cell.CellType != NPOI.SS.UserModel.CellType.Formula) continue;
            var tokens = evaluator.GetFormulaTokens(new HSSFEvaluationCell(cell));
            var token = tokens.OfType<NameXPtg>().Where(t => addIns.Contains(t.SheetRefIndex)).SingleOrDefault();
            if (token != null) aliases.Add(names[i], evaluator.ResolveNameXText(token));
        }
        return aliases;
    }

    private static int CheckRoundTrip(dynamic app, string dir, CultureInfo culture, Dictionary<string, string> cases)
    {
        var expected = new Dictionary<string, object>();
        dynamic book = app.Workbooks.Add(-4167);
        try
        {
            dynamic sheet = book.Worksheets[1];
            sheet.Name = "Cases";
            sheet.Range["C1"].Value2 = 0.1;
            sheet.Range["C2"].Value2 = 0.2;
            sheet.Range["D1"].Value2 = -100;
            sheet.Range["D2"].Value2 = 120;
            sheet.Range["E1"].Value2 = 44000;
            sheet.Range["E2"].Value2 = 44365;
            foreach (var pair in cases)
            {
                dynamic cell = sheet.Cells[expected.Count + 1, 1];
                cell.Formula = $"={pair.Key}({pair.Value})";
                cell.Calculate();
                expected.Add(pair.Key, cell.Value2);
            }
            SaveBoth(book, dir, "cases");
        }
        finally { book.Close(false); }

        var path = Path.Combine(dir, "converted.xlsx");
        using (var result = NpoiWorkbookImporter.ImportWorkbook(Path.Combine(dir, "cases.xls"),
            new NpoiImportOptions { TranslateKnownFunctionNames = true, SourceFormulaCulture = culture }))
        {
            if (result.Report.FormulaCount != cases.Count) throw new InvalidDataException("Lost formulas.");
            result.Workbook.SaveAs(path, false, SaveOptionsForDisabledCalculationEngines.NoReset);
        }
        var rows = new List<string>();
        int failures = 0;
        dynamic converted = app.Workbooks.Open(path, 0, true);
        try
        {
            dynamic sheet = converted.Worksheets["Cases"];
            foreach (var pair in expected)
            {
                dynamic cell = sheet.Cells[rows.Count + 1, 1];
                cell.Dirty();
                cell.Calculate();
                object actual = cell.Value2;
                string formula = cell.Formula;
                bool ok = formula.StartsWith("=" + pair.Key + "(", StringComparison.OrdinalIgnoreCase) &&
                    Matches(pair.Value, actual);
                if (!ok) failures++;
                rows.Add($"{pair.Key}\t{(ok ? "pass" : "fail")}\t{pair.Value}\t{actual}");
            }
        }
        finally { converted.Close(false); }
        Write(dir, "recalculation.tsv", rows);
        return failures;
    }

    private static bool Matches(object expected, object actual) => (expected, actual) switch
    {
        (double a, double b) => Math.Abs(a - b) <= 1e-12 * Math.Max(1, Math.Abs(a)),
        (string a, string b) => a == b,
        (bool a, bool b) => a == b,
        _ => false // An Excel error in both files is not a successful calculation.
    };
}
