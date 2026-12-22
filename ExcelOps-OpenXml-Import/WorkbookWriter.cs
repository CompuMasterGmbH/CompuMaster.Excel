using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CompuMaster.Excel.ExcelOps;

internal sealed class WorkbookWriter : IDisposable
{
    private readonly MemoryStream buffer;
    private readonly ImportBudget budget;
    private readonly SpreadsheetDocument document;
    private readonly WorkbookPart part;
    private readonly Sheets sheets = new();
    private readonly NumberingFormats formats = new();
    private readonly CellFormats styles = new(new CellFormat { NumberFormatId = 0 });
    private readonly Dictionary<string, uint> styleIds = new(StringComparer.Ordinal);
    private SheetData data = null!;
    private Worksheet worksheet = null!;
    private Row? row;
    private MergeCells? merges;
    internal WorkbookImportReport Report { get; }

    internal WorkbookWriter(bool date1904, ImportBudget budget)
    {
        this.budget = budget;
        Report = new WorkbookImportReport(budget);
        buffer = budget.CreateOutput();
        document = SpreadsheetDocument.Create(buffer, SpreadsheetDocumentType.Workbook);
        part = document.AddWorkbookPart();
        part.Workbook = new Workbook(new WorkbookProperties { Date1904 = date1904 }, sheets);
    }

    internal string SafeName(string name, Func<string, bool> exists)
    {
        if (!string.IsNullOrWhiteSpace(name) && name.Length <= 31 &&
            !name.StartsWith('\'') && !name.EndsWith('\'') &&
            !Regex.IsMatch(name, @"[\x00-\x1f\\/?*:\[\]]") && !exists(name))
            return name;

        int index = 1;
        string replacement;
        do replacement = "Imported" + (index++).ToString(CultureInfo.InvariantCulture);
        while (exists(replacement));

        Report.Add(new(WorkbookImportIssueKind.RenamedSheet,
            $"Invalid or duplicate worksheet name. Imported as '{replacement}'. Check dependent references.", name));
        return replacement;
    }

    internal void AddSheet(string name, SheetStateValues state)
    {
        budget.Sheets(Report.WorksheetCount + 1);
        name = SafeName(name, candidate => sheets.Elements<Sheet>()
            .Any(s => string.Equals(s.Name?.Value, candidate, StringComparison.OrdinalIgnoreCase)));
        var sheet = part.AddNewPart<WorksheetPart>();
        data = new SheetData();
        worksheet = sheet.Worksheet = new Worksheet(data);
        row = null;
        merges = null;
        sheets.Append(new Sheet
        {
            Name = name, SheetId = (uint)++Report.WorksheetCount, State = state, Id = part.GetIdOfPart(sheet)
        });
    }

    internal static string Address(int row, int column)
    {
        var prefix = "";
        for (int c = column + 1; c > 0; c = (c - 1) / 26)
            prefix = (char)('A' + (c - 1) % 26) + prefix;
        return prefix + (row + 1).ToString(CultureInfo.InvariantCulture);
    }

    internal void Merge(int top, int left, int bottom, int right)
    {
        budget.Merge();
        if (merges == null) worksheet.Append(merges = new MergeCells());
        merges.Append(new MergeCell { Reference = Address(top, left) + ":" + Address(bottom, right) });
    }

    private uint Style(string format)
    {
        if (styleIds.TryGetValue(format, out var index)) return index;
        budget.Styles(styleIds.Count + 2);
        index = (uint)styleIds.Count + 1;
        styleIds.Add(format, index);
        formats.Append(new NumberingFormat { NumberFormatId = 163 + index, FormatCode = format });
        styles.Append(new CellFormat { NumberFormatId = 163 + index, ApplyNumberFormat = true });
        return index;
    }

    // Escape literal SpreadsheetML escapes, XML control characters and unpaired UTF-16 surrogates.
    private static readonly Regex Escape = new(
        @"_(?=x[0-9a-fA-F]{4}_)|[\x00-\x08\x0B-\x0D\x0E-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]");

    private static string Encode(string value) => Escape.Replace(value, m => $"_x{(int)m.Value[0]:X4}_");

    internal void Write(int r, int column, object? value, string? format, int? error,
        string? formula = null, string? arrayRange = null)
    {
        if (value == null && formula == null && error == null) return;
        budget.Cells(Report.CellCount + 1);
        budget.Text((long)((value as string)?.Length ?? 0) + (formula?.Length ?? 0) + (format?.Length ?? 0));
        if (row == null || row.RowIndex!.Value != r + 1)
            data.Append(row = new Row { RowIndex = (uint)r + 1 });
        var cell = new Cell { CellReference = Address(r, column) };
        row.Append(cell);
        Report.CellCount++;
        if (!string.IsNullOrEmpty(format) && !format.Equals("General", StringComparison.OrdinalIgnoreCase))
            cell.StyleIndex = Style(format);

        if (formula != null)
        {
            Report.FormulaCount++;
            cell.CellFormula = new CellFormula(Encode(formula));
            if (arrayRange != null)
            {
                cell.CellFormula.FormulaType = CellFormulaValues.Array;
                cell.CellFormula.Reference = arrayRange;
            }
        }
        if (error.HasValue)
        {
            cell.DataType = CellValues.Error;
            cell.CellValue = new CellValue(error.Value switch
            {
                0 => "#NULL!", 7 => "#DIV/0!", 15 => "#VALUE!", 23 => "#REF!", 29 => "#NAME?",
                36 => "#NUM!", 42 => "#N/A", 43 => "#GETTING_DATA",
                _ => throw new InvalidDataException($"Unknown Excel error code {error}.")
            });
        }
        else if (value is string text)
        {
            if (formula == null)
            {
                cell.DataType = CellValues.InlineString;
                cell.InlineString = new InlineString(new Text(Encode(text)) { Space = SpaceProcessingModeValues.Preserve });
            }
            else
            {
                cell.DataType = CellValues.String;
                cell.CellValue = new CellValue(Encode(text));
            }
        }
        else if (value is bool flag)
        {
            cell.DataType = CellValues.Boolean;
            cell.CellValue = new CellValue(flag ? "1" : "0");
        }
        else if (value != null)
        {
            double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            if (!double.IsFinite(number)) throw new InvalidDataException("Expected a finite Excel number.");
            cell.CellValue = new CellValue(number.ToString("R", CultureInfo.InvariantCulture));
        }
    }

    private bool closed;
    private void ClosePackage()
    {
        if (closed) return;
        // A failed ZIP flush may already have disposed the underlying package.
        closed = true;
        document.Dispose();
    }

    internal WorkbookImportResult Finish()
    {
        var first = sheets.Elements<Sheet>().FirstOrDefault(s => s.State?.Value == SheetStateValues.Visible)
            ?? throw new NotSupportedException("Import requires a visible worksheet.");
        var index = (uint)sheets.Elements<Sheet>().TakeWhile(s => s != first).Count();
        part.Workbook!.InsertBefore(new BookViews(new WorkbookView { ActiveTab = index }), sheets);
        var styleSheet = part.AddNewPart<WorkbookStylesPart>().Stylesheet = new Stylesheet();
        if (formats.HasChildren) styleSheet.Append(formats);
        styleSheet.Append(
            new Fonts(new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" })),
            new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                new Fill(new PatternFill { PatternType = PatternValues.Gray125 })),
            new Borders(new Border()), new CellStyleFormats(new CellFormat()), styles,
            new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }));
        ClosePackage();
        return WorkbookImportResult.Open(buffer, Report);
    }

    public void Dispose()
    {
        try { ClosePackage(); }
        finally { buffer.Dispose(); }
    }
}
