using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.NUnit;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using NUnit.Framework;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises worksheet selection and protection through actual Avalonia input.</summary>
[SetUICulture("en-US")]
public sealed class WorksheetSelectionTests
{
    private const string Sheet = "Sheet1";
    private const double HeaderWidth = 56;
    private const double HeaderHeight = 24;

    /// <summary>Verifies selecting row, column, whole worksheet and cell scopes while viewing a bounded region.</summary>
    [AvaloniaTest]
    public void HeadersAndCornerSelectTheirScopesAndRefreshKeepsTheSelection()
    {
        using var workbook = CreateWorkbook();
        var (window, preview, grid) = ShowPreview(workbook);
        try
        {
            var geometry = workbook.ReadWorksheetPreview(Sheet, 0, 0, 2, 2);
            var secondRowCenter = HeaderHeight + geometry.RowHeights[0] + geometry.RowHeights[1] / 2;
            var secondColumnCenter = HeaderWidth + geometry.ColumnWidths[0] + geometry.ColumnWidths[1] / 2;
            AssertSelection(preview, WorksheetSelectionKind.Cell, "A1");

            Click(window, grid, new Point(HeaderWidth / 2, secondRowCenter));
            AssertSelection(preview, WorksheetSelectionKind.Row, "A2");
            preview.Refresh();
            Dispatcher.UIThread.RunJobs();
            AssertSelection(preview, WorksheetSelectionKind.Row, "A2");

            Click(window, grid, new Point(secondColumnCenter, HeaderHeight / 2));
            AssertSelection(preview, WorksheetSelectionKind.Column, "B1");
            Click(window, grid, new Point(HeaderWidth / 2, HeaderHeight / 2));
            AssertSelection(preview, WorksheetSelectionKind.Worksheet, "A1");
            Click(window, grid, new Point(secondColumnCenter, secondRowCenter));
            AssertSelection(preview, WorksheetSelectionKind.Cell, "B2");

            preview.SelectedWorksheet = "Details";
            Dispatcher.UIThread.RunJobs();
            AssertSelection(preview, WorksheetSelectionKind.Cell, "A1");
            preview.Workbook = null;
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.None));
            Assert.That(preview.ActiveCellAddress, Is.Null);
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies pointer and keyboard context requests report their actual worksheet selection targets.</summary>
    [AvaloniaTest]
    public void ContextRequestsIdentifyTheHeaderTargetAndKeyboardSelection()
    {
        using var workbook = CreateWorkbook();
        var (window, preview, grid) = ShowPreview(workbook);
        try
        {
            var requests = new List<WorksheetContextRequestedEventArgs>();
            preview.WorksheetContextRequested += (_, request) => requests.Add(request);
            var geometry = workbook.ReadWorksheetPreview(Sheet, 0, 0, 2, 2);
            var secondRowCenter = HeaderHeight + geometry.RowHeights[0] + geometry.RowHeights[1] / 2;
            Click(window, grid, new Point(HeaderWidth / 2, secondRowCenter), MouseButton.Right);

            Assert.That(requests, Has.Count.EqualTo(1));
            Assert.That(requests[0].WorksheetName, Is.EqualTo(Sheet));
            Assert.That(requests[0].Kind, Is.EqualTo(WorksheetSelectionKind.Row));
            Assert.That(requests[0].RowIndex, Is.EqualTo(1));
            Assert.That(requests[0].ColumnIndex, Is.Zero);
            Assert.That(requests[0].Position, Is.Not.Null);
            AssertSelection(preview, WorksheetSelectionKind.Row, "A2");

            Press(window, Key.Space, PhysicalKey.Space, RawInputModifiers.Control);
            AssertSelection(preview, WorksheetSelectionKind.Column, "A2");
            Press(window, Key.F10, PhysicalKey.F10, RawInputModifiers.Shift);
            Assert.That(requests, Has.Count.EqualTo(2));
            Assert.That(requests[1].Kind, Is.EqualTo(WorksheetSelectionKind.Column));
            Assert.That(requests[1].Position, Is.Null);
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies protection limits interactive, programmatic and context selection to allowed cells.</summary>
    [AvaloniaTest]
    public void WorksheetProtectionRejectsDisallowedCellsAndHeaderSelections()
    {
        using var workbook = CreateWorkbook();
        workbook.SetCellLocked(new ExcelCell(Sheet, "B2", ExcelCell.ValueTypes.All), locked: false);
        workbook.SetWorksheetAllowedActions(Sheet, ExcelWorksheetAllowedActions.SelectUnlockedCells);
        var (window, preview, grid) = ShowPreview(workbook);
        try
        {
            var requests = new List<WorksheetContextRequestedEventArgs>();
            preview.WorksheetContextRequested += (_, request) => requests.Add(request);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.None));
            preview.SelectCell(1, 1);
            AssertSelection(preview, WorksheetSelectionKind.Cell, "B2");

            preview.SelectCell(0, 0);
            AssertSelection(preview, WorksheetSelectionKind.Cell, "B2");
            Click(window, grid, new Point(HeaderWidth + 8, HeaderHeight + 8), MouseButton.Right);
            Assert.That(requests, Is.Empty);
            Click(window, grid, new Point(HeaderWidth / 2, HeaderHeight / 2));
            AssertSelection(preview, WorksheetSelectionKind.Cell, "B2");

            workbook.SetWorksheetAllowedActions(Sheet, ExcelWorksheetAllowedActions.SelectLockedCells);
            preview.Refresh();
            Dispatcher.UIThread.RunJobs();
            AssertSelection(preview, WorksheetSelectionKind.Cell, "A1");
            preview.SelectCell(1, 1);
            AssertSelection(preview, WorksheetSelectionKind.Cell, "A1");
        }
        finally
        {
            window.Close();
        }
    }

    private static OpenXmlExcelDataOperations CreateWorkbook()
    {
        var workbook = new OpenXmlExcelDataOperations((string?)null, ExcelDataOperationsBase.OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile));
        workbook.WriteCellValue(Sheet, 2, 2, "Fixture");
        workbook.AddSheet("Details");
        return workbook;
    }

    private static (Window Window, WorksheetPreviewControl Preview, Control Grid) ShowPreview(OpenXmlExcelDataOperations workbook)
    {
        var preview = new WorksheetPreviewControl { Workbook = workbook, ShowFullGrid = true };
        var window = new Window { Width = 480, Height = 250, Content = preview };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        var grid = preview.GetVisualDescendants().OfType<Control>().Single(child => child.Name == "WorksheetGrid");
        return (window, preview, grid);
    }

    private static void AssertSelection(WorksheetPreviewControl preview, WorksheetSelectionKind kind, string address)
    {
        Assert.That(preview.SelectionKind, Is.EqualTo(kind));
        Assert.That(preview.ActiveCellAddress, Is.EqualTo(address));
    }

    private static void Click(Window window, Control grid, Point position, MouseButton button = MouseButton.Left)
    {
        var point = grid.TranslatePoint(position, window) ?? throw new AssertionException("The grid is not attached.");
        window.MouseDown(point, button);
        window.MouseUp(point, button);
        Dispatcher.UIThread.RunJobs();
    }

    private static void Press(Window window, Key key, PhysicalKey physicalKey, RawInputModifiers modifiers)
    {
        window.KeyPress(key, modifiers, physicalKey, null);
        window.KeyRelease(key, modifiers, physicalKey, null);
        Dispatcher.UIThread.RunJobs();
    }
}
