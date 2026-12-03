using System;
using System.Collections.Generic;
using System.Globalization;
using System.Drawing;
using System.Windows.Forms;
using CompuMaster.Excel.ExcelOps;

namespace SpreadsheetPreviewSample;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        using var form = new PreviewForm();
        if (args.Length == 1 && args[0] == "--smoke")
            return form.SampleDisplayed() ? 0 : 1;
        Application.Run(form);
        return 0;
    }
}

internal sealed class PreviewForm : Form
{
    private const int PageRows = 50;
    private const int PageColumns = 20;

    private readonly DataGridView _grid = new()
    {
        Dock = DockStyle.Fill,
        ReadOnly = true,
        VirtualMode = true,
        AllowUserToAddRows = false,
        AllowUserToDeleteRows = false,
    };
    private readonly ComboBox _sheet = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 180 };
    private readonly NumericUpDown _row = new() { Minimum = 1, Width = 85, AccessibleName = "First row" };
    private readonly NumericUpDown _column = new() { Minimum = 1, Width = 75, AccessibleName = "First column" };
    private readonly Dictionary<(int Row, int Column), string> _values = new();
    private OpenXmlExcelDataOperations? _workbook;

    internal PreviewForm()
    {
        Text = "Worksheet Preview – WinForms (.NET Framework 4.8)";
        Size = new Size(960, 600);
        var open = new Button { Text = "Open workbook…", AutoSize = true };
        var toolbar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 38, Padding = new Padding(6) };
        toolbar.Controls.AddRange(new Control[]
        {
            open, _sheet, new Label { Text = "First row", AutoSize = true }, _row,
            new Label { Text = "First column", AutoSize = true }, _column,
        });
        Controls.Add(_grid);
        Controls.Add(toolbar);
        _grid.CellValueNeeded += (_, e) =>
        {
            if (_values.TryGetValue((e.RowIndex, e.ColumnIndex), out var text))
                e.Value = text;
        };
        open.Click += (_, _) => OpenWorkbook();
        ReplaceWorkbook(PreviewSampleWorkbook.Create());
        _sheet.SelectedIndexChanged += (_, _) => LoadSheet();
        _row.ValueChanged += (_, _) => LoadPage();
        _column.ValueChanged += (_, _) => LoadPage();
    }

    internal bool SampleDisplayed()
    {
        return _sheet.Items.Count >= 2 && _grid.RowCount > 2
            && Equals(_grid.Rows[0].Cells[0].Value, "Equipment budget");
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
            _workbook?.Dispose();
        base.Dispose(disposing);
    }

    private void OpenWorkbook()
    {
        using var dialog = new OpenFileDialog { Filter = "Excel workbooks (*.xlsx)|*.xlsx" };
        if (dialog.ShowDialog(this) != DialogResult.OK)
            return;

        try
        {
            ReplaceWorkbook(new OpenXmlExcelDataOperations(dialog.FileName,
                ExcelDataOperationsBase.OpenMode.OpenExistingFile,
                new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)));
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Could not open workbook", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private void ReplaceWorkbook(OpenXmlExcelDataOperations workbook)
    {
        var sheets = workbook.GetWorksheetPreviewNames();
        var previous = _workbook;
        _workbook = workbook;
        _sheet.Items.Clear();
        foreach (var sheet in sheets)
            _sheet.Items.Add(sheet);
        if (_sheet.Items.Count > 0) _sheet.SelectedIndex = 0;
        LoadSheet();
        previous?.Dispose();
    }

    private void LoadSheet()
    {
        _row.Value = 1;
        _column.Value = 1;
        if (_workbook is not null && _sheet.SelectedItem is string sheet)
        {
            var info = _workbook.GetWorksheetPreviewInfo(sheet);
            _row.Maximum = Math.Max(1, info.RowCount);
            _column.Maximum = Math.Max(1, info.ColumnCount);
        }
        LoadPage();
    }

    private void LoadPage()
    {
        _grid.Rows.Clear();
        _grid.Columns.Clear();
        _values.Clear();
        if (_workbook is null || _sheet.SelectedItem is not string sheet)
            return;

        var firstRow = (int)_row.Value - 1;
        var firstColumn = (int)_column.Value - 1;
        var rows = Math.Min(PageRows, (int)_row.Maximum - firstRow);
        var columns = Math.Min(PageColumns, (int)_column.Maximum - firstColumn);
        var page = _workbook.ReadWorksheetPreview(sheet, firstRow, firstColumn, rows, columns);

        foreach (var cell in page.Cells)
        {
            var row = cell.RowIndex - firstRow;
            var column = cell.ColumnIndex - firstColumn;
            if (row >= 0 && row < rows && column >= 0 && column < columns)
                _values[(row, column)] = cell.IsFormulaResultMissing ? "…" : cell.Text;
        }

        for (var column = 0; column < columns; column++)
        {
            var address = ExcelCell.LocalCellAddress(0, firstColumn + column);
            var heading = address.Substring(0, address.Length - 1);
            _grid.Columns.Add(heading, heading);
            _grid.Columns[column].Visible = page.ColumnWidths[column] > 0;
        }
        _grid.RowCount = rows;
        _grid.ClearSelection();
        _grid.CurrentCell = null;
        for (var row = 0; row < rows; row++)
        {
            _grid.Rows[row].HeaderCell.Value = (firstRow + row + 1).ToString(CultureInfo.CurrentCulture);
            _grid.Rows[row].Visible = page.RowHeights[row] > 0;
        }
    }
}
