using System.Globalization;
using System.Xml;
using CompuMaster.Excel.ExcelOps;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

internal static class WorkbookCases
{
    private const string Sheet = "Sheet1";
    internal const int GraphRows = 48;
    internal const int SourceValue = 7;
    internal const int EditValue = 19;
    internal const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string ExternalPathRelationship =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

    internal static IEnumerable<string> Names(bool full)
    {
        foreach (string name in IoNames(full, "io")) yield return name;
        yield return "numeric/mmult/64";
        yield return "numeric/mmult/256";

        foreach (int depth in full ? new[] { 1, 4, 16 } : [1, 4])
        foreach (int fanout in full ? new[] { 1, 8, 64 } : [8, 64])
        {
            yield return $"links/depth-{depth}/fanout-{fanout}/session-full";
            yield return $"links/depth-{depth}/fanout-{fanout}/linked-full";
            yield return $"links/depth-{depth}/fanout-{fanout}/session-edit";
            yield return $"links/depth-{depth}/fanout-{fanout}/session-edit-prepared-index";
        }
    }

    internal static IEnumerable<string> IoNames(bool full, string suite)
    {
        foreach (int cells in full ? new[] { 100000, 1000000 } : [100000])
        foreach (string shape in new[] { "dense", "sparse-styled", "dense-default", "sparse-styled-default" })
            yield return $"{suite}/{shape}/{cells}";
    }

    internal static void Prepare(string root, string name)
    {
        string folder = CreateFolder(root, name);
        string[] fields = name.Split('/');
        if (fields[0] == "numeric")
        {
            PrepareMatrix(Path.Combine(folder, "input.xlsx"), int.Parse(fields[2]));
            return;
        }
        if (fields[0] is "io" or "io-profile")
        {
            int rows = int.Parse(fields[2]) / 20;
            bool sparse = fields[1].StartsWith("sparse-styled", StringComparison.Ordinal);
            bool defaultNamespace = fields[1].EndsWith("-default", StringComparison.Ordinal);
            WriteWorkbook(Path.Combine(folder, "input.xlsx"), rows, 20, sparse, null,
                (row, column) => sparse && column % 2 == 1
                    ? new Cell { DataType = CellValues.InlineString, InlineString = new InlineString(new Text($"item-{row % 257}-{column}")), StyleIndex = 1U }
                    : Number(IoValue(row, column)), defaultNamespace);
            return;
        }

        (int depth, int fanout) = Size(fields);
        WriteWorkbook(LinkFile(folder, 0), GraphRows, 1, false, null, (row, _) => Number(SourceValue + row));
        for (int level = 1; level <= depth; level++)
            WriteWorkbook(LinkFile(folder, level), GraphRows, fanout, false, Path.GetFileName(LinkFile(folder, level - 1)),
                (row, branch) => new Cell { CellFormula = new CellFormula($"'[1]{Sheet}'!A{row + 1}+{branch + 1}") });
    }

    internal static void Run(Benchmark bench, string root, string name)
    {
        string folder = Folder(root, name);
        string[] fields = name.Split('/');
        if (fields[0] == "numeric")
        {
            RunMatrix(bench, folder, int.Parse(fields[2]));
            return;
        }
        if (fields[0] == "io")
        {
            RunIo(bench, folder, int.Parse(fields[2]) / 20,
                fields[1].StartsWith("sparse-styled", StringComparison.Ordinal));
            return;
        }
        if (fields[0] == "io-profile")
        {
            ProfileWorksheetPart(bench, Path.Combine(folder, "input.xlsx"),
                fields[1].EndsWith("-default", StringComparison.Ordinal));
            return;
        }

        (int depth, int fanout) = Size(fields);
        if (fields[3] == "linked-full")
        {
            using var target = Open(LinkFile(folder, depth));
            bench.Measure("recalc-full-load-linked-files", () => target.RecalculateAll(OpenXmlExternalReferenceMode.OpenLinkedWorkbooks));
            VerifyGraph(target, depth, fanout, SourceValue);
            return;
        }

        var session = new ExcelFormulaSession();
        bool prepareIndex = fields[3] == "session-edit-prepared-index";
        bool edit = prepareIndex || fields[3] == "session-edit";
        var books = new List<OpenXmlExcelDataOperations>();
        try
        {
            for (int level = 0; level <= depth; level++)
                books.Add(Open(LinkFile(folder, level), session, automatic: edit));

            var last = books[^1];
            if (edit)
            {
                // Populate each book's dependency graph before timing the steady-state edit.
                foreach (var book in books) book.RecalculateAll();
                VerifyGraph(last, depth, fanout, SourceValue);
                if (prepareIndex && !bench.Measure("prepare-reverse-index",
                        () => books[0].PrepareReverseDependencyIndexAsync().GetAwaiter().GetResult()))
                    throw new InvalidOperationException("The prepared dependency index was discarded during an unchanged benchmark setup.");
                bench.Measure("recalc-edit", () => books[0].WriteCellValue(Sheet, 0, 0, EditValue));
                for (int level = 1; level <= depth; level++) VerifyGraph(books[level], level, fanout, EditValue);
            }
            else
            {
                bench.Measure("recalc-full-open-session", last.RecalculateAll);
                VerifyGraph(last, depth, fanout, SourceValue);
            }
        }
        finally
        {
            foreach (var book in books.AsEnumerable().Reverse()) book.Dispose();
        }
    }

    private static void ProfileWorksheetPart(Benchmark bench, string input, bool defaultNamespace)
    {
        using var document = SpreadsheetDocument.Open(input, false);
        var part = document.WorkbookPart!.WorksheetParts.Single();
        Equal(0, bench.Measure("first-number-forward-only", () => ProbeFirstNumber(part, defaultNamespace, false)));
        Equal(0, bench.Measure("first-number-and-validate-xml", () => ProbeFirstNumber(part, defaultNamespace, true)));
        var worksheet = bench.Measure("sdk-worksheet-root", () => part.Worksheet!);
        var row = bench.Measure("sdk-first-row", () => worksheet.GetFirstChild<SheetData>()!.GetFirstChild<Row>()!);
        double value = bench.Measure("sdk-first-cell-value", () =>
            double.Parse(row.GetFirstChild<Cell>()!.CellValue!.Text, CultureInfo.InvariantCulture));
        Equal(0, value);
        bench.Measure("sdk-serialize-xml", () =>
        {
            using var writer = XmlWriter.Create(Stream.Null);
            worksheet.WriteTo(writer);
        });
    }

    private static double ProbeFirstNumber(WorksheetPart part, bool defaultNamespace, bool readToEnd)
    {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
        reader.MoveToContent();
        if ((reader.LookupNamespace("") == SpreadsheetNamespace) != defaultNamespace ||
            !reader.ReadToFollowing("c", SpreadsheetNamespace) || reader.GetAttribute("r") != "A1" ||
            !reader.ReadToDescendant("v", SpreadsheetNamespace))
            throw new InvalidDataException("Unexpected worksheet layout in the synthetic I/O fixture.");
        double result = reader.ReadElementContentAsDouble();
        if (readToEnd)
            while (reader.Read()) { }
        return result;
    }

    private static void PrepareMatrix(string path, int size)
    {
        string formula = $"MMULT(A1:{Address(size - 1, size - 1)},{Address(0, size)}:{Address(size - 1, size * 2 - 1)})";
        string resultRange = $"{Address(0, size * 2)}:{Address(size - 1, size * 3 - 1)}";
        WriteWorkbook(path, size, size * 2 + 1, false, null, (row, column) =>
        {
            if (column < size) return Number(MatrixCases.LeftValue(row * size + column));
            if (column < size * 2) return Number(MatrixCases.RightValue(row * size + column - size));
            return row == 0 ? new Cell
            {
                CellFormula = new CellFormula(formula) { FormulaType = CellFormulaValues.Array, Reference = resultRange }
            } : null;
        });
    }

    private static void RunMatrix(Benchmark bench, string folder, int size)
    {
        string output = Path.Combine(folder, "output.xlsx");
        try
        {
            using var book = bench.Measure("open-file", () => Open(Path.Combine(folder, "input.xlsx")));
            bench.Measure("recalc-full-mmult", book.RecalculateAll);
            bench.Measure("save-copy-calculated", () => Save(book, output));
            using var reopened = Open(output);
            foreach (int row in new[] { 0, size / 2, size - 1 })
            foreach (int column in new[] { 0, size / 2, size - 1 })
            {
                double expected = 0;
                for (int k = 0; k < size; k++)
                    expected += MatrixCases.LeftValue(row * size + k) * MatrixCases.RightValue(k * size + column);
                double actual = Read<double>(reopened, row, size * 2 + column);
                if (!double.IsFinite(actual) || Math.Abs(expected - actual) > 1e-10 * Math.Max(1, Math.Abs(expected)))
                    throw new InvalidDataException($"Workbook MMULT result at {Address(row, size * 2 + column)} differs from {expected}.");
            }
        }
        finally
        {
            File.Delete(output);
        }
    }

    private static void RunIo(Benchmark bench, string folder, int rows, bool sparse)
    {
        string input = Path.Combine(folder, "input.xlsx");
        string output = Path.Combine(folder, "output.xlsx");
        try
        {
            using var book = bench.Measure("open-file", () => Open(input));
            int lastColumn = sparse ? 76 : 19;
            double firstRead = bench.Measure("first-cell-access", () => Read<double>(book, 0, 0));
            Equal(0, firstRead);
            bench.Measure("save-copy-unmodified", () => Save(book, output));
            using (var unchanged = Open(output)) VerifyIo(unchanged, rows, lastColumn, sparse);
            File.Delete(output);
            bench.Measure("write-one-cell", () => book.WriteCellValue(Sheet, 0, 0, EditValue));
            bench.Measure("save-copy-modified", () => Save(book, output));
            using var changed = Open(output);
            Equal(EditValue, Read<double>(changed, 0, 0));
            VerifyIo(changed, rows, lastColumn, sparse);
        }
        finally
        {
            File.Delete(output);
        }
    }

    private static void VerifyIo(OpenXmlExcelDataOperations workbook, int rows, int lastColumn, bool sparse)
    {
        if (sparse)
        {
            if (Read<string>(workbook, rows - 1, lastColumn) != $"item-{(rows - 1) % 257}-19")
                throw new InvalidDataException("Text did not survive the XLSX round trip.");
            lastColumn = 72;
        }
        Equal(IoValue(rows - 1, sparse ? 18 : 19), Read<double>(workbook, rows - 1, lastColumn));
    }

    private static void VerifyGraph(OpenXmlExcelDataOperations workbook, int depth, int fanout, int firstSource)
    {
        for (int row = 0; row < GraphRows; row++)
        for (int branch = 0; branch < fanout; branch++)
        {
            double expected = (row == 0 ? firstSource : SourceValue + row) + depth + branch;
            if (Read<double>(workbook, row, branch) != expected)
                throw new InvalidDataException($"Graph result {Address(row, branch)} at level {depth} differs from {expected}.");
        }
    }

    internal static OpenXmlExcelDataOperations Open(string path, ExcelFormulaSession? session = null, bool automatic = false) =>
        new(path, OpenMode.OpenExistingFile, new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
        {
            DisableInitialCalculation = true, CalculateOnCellEdit = automatic, DisableCalculationEngine = false,
            FormulaEvaluationCulture = CultureInfo.InvariantCulture, FormulaSession = session
        });

    internal static void Save(OpenXmlExcelDataOperations workbook, string output) =>
        workbook.SaveCopyAs(output, false, SaveOptionsForDisabledCalculationEngines.NoReset);

    internal static T Read<T>(OpenXmlExcelDataOperations workbook, int row, int column) =>
        workbook.LookupCellValue<T>(Sheet, row, column, FormulaCalculationMode.UseCachedValueOnly);

    internal static void WriteWorkbook(string path, int rows, int columns, bool sparse, string? externalPath,
        Func<int, int, Cell?> buildCell, bool defaultNamespace = false)
    {
        using var document = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        var workbook = document.AddWorkbookPart();
        var sheet = workbook.AddNewPart<WorksheetPart>();
        workbook.Workbook = new Workbook(new Sheets(new Sheet { Name = Sheet, SheetId = 1, Id = workbook.GetIdOfPart(sheet) }));
        if (sparse)
        {
            var styles = workbook.AddNewPart<WorkbookStylesPart>();
            styles.Stylesheet = new Stylesheet(
                new Fonts(new Font(), new Font(new Bold())),
                new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 })),
                new Borders(new Border()),
                new CellStyleFormats(new CellFormat()),
                new CellFormats(new CellFormat(), new CellFormat { FontId = 1, ApplyFont = true }));
            styles.Stylesheet.Save();
        }
        if (externalPath is not null)
        {
            var part = workbook.AddNewPart<ExternalWorkbookPart>();
            var relationship = part.AddExternalRelationship(ExternalPathRelationship, new Uri(externalPath, UriKind.Relative));
            part.ExternalLink = new ExternalLink(new ExternalBook(new SheetNames(new SheetName { Val = Sheet })) { Id = relationship.Id });
            part.ExternalLink.Save();
            workbook.Workbook.AppendChild(new ExternalReferences(new ExternalReference { Id = workbook.GetIdOfPart(part) }));
        }
        workbook.Workbook.AppendChild(new CalculationProperties { CalculationMode = CalculateModeValues.Auto });
        workbook.Workbook.Save();
        using var writer = OpenXmlWriter.Create(sheet);
        var worksheet = new Worksheet();
        if (defaultNamespace)
            writer.WriteStartElement(worksheet, worksheet.GetAttributes(),
                [new KeyValuePair<string, string>("", SpreadsheetNamespace)]);
        else
            writer.WriteStartElement(worksheet);
        writer.WriteStartElement(new SheetData());
        for (int row = 0; row < rows; row++)
        {
            writer.WriteStartElement(new Row { RowIndex = (uint)row + 1 });
            for (int column = 0; column < columns; column++)
            {
                Cell? cell = buildCell(row, column);
                if (cell is null) continue;
                cell.CellReference = Address(row, sparse ? column * 4 : column);
                writer.WriteElement(cell);
            }
            writer.WriteEndElement();
        }
        writer.WriteEndElement();
        writer.WriteEndElement();
    }

    internal static Cell Number(double value) => new() { CellValue = new CellValue(value) };

    internal static string Address(int row, int column) =>
        (column < 26 ? $"{(char)('A' + column)}" : AddressColumn(column)) + (row + 1).ToString(CultureInfo.InvariantCulture);

    private static string AddressColumn(int column) =>
        (column >= 26 ? AddressColumn(column / 26 - 1) : "") + (char)('A' + column % 26);

    internal static void Equal(double expected, double actual)
    {
        if (expected != actual) throw new InvalidDataException($"Expected {expected}, got {actual}.");
    }

    internal static double IoValue(int row, int col) => row * 31 + col;
    internal static (int Depth, int Fanout) Size(string[] fields) => (int.Parse(fields[1][6..]), int.Parse(fields[2][7..]));
    internal static string LinkFile(string folder, int level) => Path.Combine(folder, $"level-{level:D2}.xlsx");
    internal static string Folder(string root, string name) => Path.Combine(root, name.Replace('/', '-'));
    private static string CreateFolder(string root, string name) => Directory.CreateDirectory(Folder(root, name)).FullName;
}
