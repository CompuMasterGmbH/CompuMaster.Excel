using NPOI.HSSF.Record;
using NPOI.HSSF.UserModel;
using NPOI.SS.Formula;
using NPOI.SS.Formula.PTG;
using NPOI.SS.UserModel;

namespace CompuMaster.Excel.ExcelOps;

// Let NPOI render tokens. Overriding only ResolveNameXText keeps quoted text, local names,
// built-in function IDs and normal sheet references out of the translation path.
internal sealed class FormulaImport : IFormulaRenderingWorkbook
{
    private static readonly Lazy<Dictionary<string, string>> GermanNames = new(LoadNames);
    private readonly HSSFEvaluationWorkbook renderer;
    private readonly HashSet<int> addInSheets = new();
    private readonly WorkbookImportReport report;
    private static readonly Dictionary<string, string> ItalianNames = new(StringComparer.OrdinalIgnoreCase)
    {
        ["DATA.MESE"] = "EDATE",
        ["FINE.MESE"] = "EOMONTH",
        ["GIORNI.LAVORATIVI.TOT"] = "NETWORKDAYS"
    };
    private readonly Dictionary<string, string>? aliases;
    private readonly bool allowFallback;
    private bool unresolved;
    private bool translated;

    internal FormulaImport(HSSFWorkbook source, NpoiImportOptions options, WorkbookImportReport report)
    {
        this.report = report;
        renderer = HSSFEvaluationWorkbook.Create(source);
        allowFallback = options.AllowCachedValueFallback;
        var records = source.Workbook.Records;
        var country = records.OfType<CountryRecord>().FirstOrDefault();
        if (options.TranslateKnownFunctionNames)
        {
            string? language = options.SourceFormulaCulture?.TwoLetterISOLanguageName ?? country switch
            {
                { DefaultCountry: 49 or 43, CurrentCountry: 49 or 43 } => "de",
                { DefaultCountry: 39, CurrentCountry: 39 } => "it",
                _ => null
            };
            aliases = language switch { "de" => GermanNames.Value, "it" => ItalianNames, _ => null };
        }

        var books = records.OfType<SupBookRecord>().ToArray();
        int index = 0;
        foreach (var sheets in records.OfType<ExternSheetRecord>())
        {
            for (int i = 0; i < sheets.NumOfRefs; i++, index++)
            {
                int book = sheets.GetExtbookIndexFromRefIndex(i);
                if (book >= 0 && book < books.Length && books[book].IsAddInFunctions)
                    addInSheets.Add(index);
            }
        }
    }

    private static Dictionary<string, string> LoadNames()
    {
        using var stream = typeof(FormulaImport).Assembly.GetManifestResourceStream("GermanFormulaNames.tsv")!;
        using var reader = new StreamReader(stream);
        // Only map the legacy add-in functions identified in Excel BIFF8 fixtures.
        // A display-name dictionary also contains built-ins and must not rename arbitrary UDFs.
        var supported = new HashSet<string>(StringComparer.Ordinal)
        {
            "ACCRINT", "ACCRINTM", "AMORDEGRC", "AMORLINC", "BIN2DEC", "BIN2HEX", "BIN2OCT",
            "COMPLEX", "CONVERT", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM",
            "COUPPCD", "CUMIPMT", "CUMPRINC", "DEC2BIN", "DEC2HEX", "DEC2OCT", "DISC", "DOLLARDE",
            "DOLLARFR", "EDATE", "EFFECT", "EOMONTH", "ERF", "ERFC", "FACTDOUBLE", "FVSCHEDULE",
            "GCD", "GESTEP", "HEX2BIN", "HEX2DEC", "HEX2OCT", "IMAGINARY", "IMCONJUGATE", "IMPOWER",
            "IMPRODUCT", "IMREAL", "IMSQRT", "IMSUM", "INTRATE", "ISEVEN", "ISODD", "LCM", "MROUND",
            "MULTINOMIAL", "NETWORKDAYS", "OCT2BIN", "OCT2DEC", "OCT2HEX", "ODDFPRICE", "ODDFYIELD",
            "ODDLPRICE", "ODDLYIELD", "PRICE", "PRICEDISC", "PRICEMAT", "RANDBETWEEN", "RECEIVED",
            "SERIESSUM", "SQRTPI", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "WEEKNUM", "WORKDAY",
            "XIRR", "XNPV", "YEARFRAC", "YIELD", "YIELDDISC", "YIELDMAT"
        };
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        while (reader.ReadLine() is { } line)
        {
            var pair = line.Split('\t');
            if (supported.Contains(pair[0]) && pair[0] != pair[1]) names.Add(pair[1], pair[0]);
        }
        return names;
    }

    internal string? Render(ICell cell)
    {
        string? original = null;
        try
        {
            original = cell.CellFormula;
            var tokens = renderer.GetFormulaTokens(new HSSFEvaluationCell(cell));
            // Work on a private copy. Shared formulas may reuse the same token objects.
            var renderTokens = tokens.ToArray();
            bool needsRendering = false;
            for (int i = 0; i < renderTokens.Length; i++)
            {
                switch (renderTokens[i])
                {
                    case Ref3DPtg reference:
                        CheckWorkbook(reference.ExternSheetIndex);
                        break;
                    case Area3DPtg area:
                        CheckWorkbook(area.ExternSheetIndex);
                        break;
                    case NameXPtg:
                        needsRendering = true;
                        break;
                    case ArrayPtg array:
                        // HSSF 2.7.7 surrounds array strings with quotes but leaves embedded quotes single.
                        var values = array.GetTokenArrayValues();
                        if (!values.Any(row => row.OfType<string>().Any(text => text.Contains('"')))) break;
                        renderTokens[i] = new ArrayPtg(values.Select(row => row.Select(value =>
                            value is string text ? text.Replace("\"", "\"\"") : value).ToArray()).ToArray());
                        needsRendering = true;
                        break;
                }
            }
            if (!needsRendering) return original;
            unresolved = translated = false;
            var converted = FormulaRenderer.ToFormulaString(this, renderTokens);
            if (unresolved)
                report.Add(new(WorkbookImportIssueKind.UnresolvedReference,
                    "Check the external or add-in name before recalculation.", cell.Sheet.SheetName,
                    WorkbookWriter.Address(cell.RowIndex, cell.ColumnIndex), original, converted));
            if (translated)
                report.Add(new(WorkbookImportIssueKind.TranslatedFunction,
                    "Translated a known add-in name.", cell.Sheet.SheetName,
                    WorkbookWriter.Address(cell.RowIndex, cell.ColumnIndex), original, converted));
            return converted;
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or NotSupportedException
            or IndexOutOfRangeException or NotImplementedException)
        {
            var address = WorkbookWriter.Address(cell.RowIndex, cell.ColumnIndex);
            if (!allowFallback)
                throw new NotSupportedException($"Cannot import formula at {cell.Sheet.SheetName}!{address}.", ex);
            report.Add(new(WorkbookImportIssueKind.MissingFormula,
                "Used the cached result because the formula could not be rendered. " + ex.Message,
                cell.Sheet.SheetName, address, original));
            return null;
        }
    }

    private void CheckWorkbook(int index)
    {
        if (!string.IsNullOrEmpty(renderer.GetExternalSheet(index)?.WorkbookName))
            throw new NotSupportedException("An external workbook reference requires a link part that is not imported.");
    }

    string IFormulaRenderingWorkbook.ResolveNameXText(NameXPtg name)
    {
        var text = renderer.ResolveNameXText(name);
        if (aliases != null && addInSheets.Contains(name.SheetRefIndex) && aliases.TryGetValue(text, out var function))
        {
            translated = true;
            return function;
        }
        unresolved = true;
        return text;
    }

    ExternalSheet IFormulaRenderingWorkbook.GetExternalSheet(int index) => renderer.GetExternalSheet(index);
    string IFormulaRenderingWorkbook.GetSheetFirstNameByExternSheet(int index) => renderer.GetSheetFirstNameByExternSheet(index);
    string IFormulaRenderingWorkbook.GetSheetLastNameByExternSheet(int index) => renderer.GetSheetLastNameByExternSheet(index);
    string IFormulaRenderingWorkbook.GetNameText(NamePtg name) => renderer.GetNameText(name);
}
