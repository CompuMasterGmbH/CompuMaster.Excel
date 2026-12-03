using System.Runtime.InteropServices;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Headless.NUnit;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Platform;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using NUnit.Framework;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the worksheet grid's keyboard and pointer selection gestures.</summary>
public sealed class WorksheetGridInteractionTests
{
    private const string Sheet = "Sheet1";
    private const double HeaderWidth = 56;
    private const double HeaderHeight = 24;
    private const int LastExcelRow = 1_048_575;
    private const int LastExcelColumn = 16_383;
    private const RawInputModifiers ControlShift = RawInputModifiers.Control | RawInputModifiers.Shift;

    /// <summary>Verifies tab, enter, bounds, range extension and worksheet switching through actual key events.</summary>
    [AvaloniaTest]
    public void WorksheetKeyboardNavigationDistinguishesMovementFromSelectionExtension()
    {
        using var workbook = CreateWorkbook();
        workbook.WriteCellValue("Details", 4, 4, "Extent");
        workbook.SetRowHidden("Details", 1, hidden: true);
        workbook.SetColumnHidden("Details", 1, hidden: true);
        var (window, preview, grid) = ShowPreview(workbook);
        try
        {
            Assert.That(grid.Focus(), Is.True);
            Press(window, Key.Tab, PhysicalKey.Tab);
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("B1"));
            Press(window, Key.Tab, PhysicalKey.Tab, RawInputModifiers.Shift);
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("A1"));
            Press(window, Key.Enter, PhysicalKey.Enter);
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("A2"));
            Press(window, Key.Enter, PhysicalKey.Enter, RawInputModifiers.Shift);
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("A1"));

            Press(window, Key.Right, PhysicalKey.ArrowRight, RawInputModifiers.Shift);
            Press(window, Key.Down, PhysicalKey.ArrowDown, RawInputModifiers.Shift);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Range));
            AssertRanges(preview, (0, 0, 1, 1));
            Press(window, Key.Up, PhysicalKey.ArrowUp, RawInputModifiers.Shift);
            AssertRanges(preview, (0, 0, 0, 1));

            Press(window, Key.End, PhysicalKey.End, RawInputModifiers.Control);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Cell));
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("E5"));
            Press(window, Key.Home, PhysicalKey.Home, ControlShift);
            AssertRanges(preview, (0, 0, 4, 4));
            Press(window, Key.Home, PhysicalKey.Home, RawInputModifiers.Control);
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("A1"));
            Press(window, Key.End, PhysicalKey.End, ControlShift);
            AssertRanges(preview, (0, 0, 4, 4));

            Press(window, Key.PageDown, PhysicalKey.PageDown, RawInputModifiers.Control);
            Assert.That(preview.SelectedWorksheet, Is.EqualTo("Details"));
            Assert.That(grid.IsFocused, Is.True);
            Press(window, Key.Right, PhysicalKey.ArrowRight, RawInputModifiers.Shift);
            Press(window, Key.Down, PhysicalKey.ArrowDown, RawInputModifiers.Shift);
            AssertRanges(preview, (0, 0, 2, 2));
            Press(window, Key.PageUp, PhysicalKey.PageUp, RawInputModifiers.Control);
            Assert.That(preview.SelectedWorksheet, Is.EqualTo(Sheet));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies row and column selections extend along their own axes.</summary>
    [AvaloniaTest]
    public void ShiftArrowsExtendWholeRowsOrColumnsAndControlShiftSpaceSelectsTheSheet()
    {
        using var workbook = CreateWorkbook();
        var (window, preview, grid) = ShowPreview(workbook);
        try
        {
            preview.SelectCell(1, 1);
            Assert.That(grid.Focus(), Is.True);
            Press(window, Key.Space, PhysicalKey.Space, RawInputModifiers.Shift);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Row));
            Press(window, Key.Down, PhysicalKey.ArrowDown, RawInputModifiers.Shift);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Row));
            AssertRanges(preview, (1, 0, 2, LastExcelColumn));

            preview.SelectCell(1, 1);
            Press(window, Key.Space, PhysicalKey.Space, RawInputModifiers.Control);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Column));
            Press(window, Key.Left, PhysicalKey.ArrowLeft, RawInputModifiers.Shift);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Column));
            AssertRanges(preview, (0, 0, LastExcelRow, 1));

            Press(window, Key.Space, PhysicalKey.Space, ControlShift);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Worksheet));
            AssertRanges(preview, (0, 0, LastExcelRow, LastExcelColumn));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies mouse gestures keep disjoint rectangles and never tint the gaps between them.</summary>
    [AvaloniaTest]
    public void DragAndControlGesturesRenderDisjointRangesAndRightClickPreservesAnExistingSelection()
    {
        using var workbook = CreateWorkbook();
        var (window, preview, grid) = ShowPreview(workbook);
        try
        {
            var geometry = workbook.ReadWorksheetPreview(Sheet, 0, 0, 5, 5);
            Point At(int row, int column) => CellCenter(window, grid, geometry, row, column);
            Drag(window, At(0, 0), At(1, 1));
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Range));
            AssertRanges(preview, (0, 0, 1, 1));
            Drag(window, At(3, 3), At(4, 4), RawInputModifiers.Control);
            Click(window, At(4, 0), RawInputModifiers.Control);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.MultipleRanges));
            AssertRanges(preview, (0, 0, 1, 1), (3, 3, 4, 4), (4, 0, 4, 0));

            using (var frame = window.CaptureRenderedFrame() ?? throw new AssertionException("Avalonia produced no preview frame."))
            using (var pixels = frame.Lock())
            {
                Assert.That(pixels.Format, Is.EqualTo(PixelFormat.Rgba8888));
                Assert.That(ReadPixel(pixels, At(0, 0)).R, Is.LessThan(250));
                Assert.That(ReadPixel(pixels, At(3, 3)).R, Is.LessThan(250));
                Assert.That(ReadPixel(pixels, At(2, 2)), Is.EqualTo(Colors.White));
            }

            var requests = new List<WorksheetContextRequestedEventArgs>();
            preview.WorksheetContextRequested += (_, request) => requests.Add(request);
            Click(window, At(1, 1), button: MouseButton.Right);
            Assert.That(requests.Single().Kind, Is.EqualTo(WorksheetSelectionKind.MultipleRanges));
            AssertRanges(preview, (0, 0, 1, 1), (3, 3, 4, 4), (4, 0, 4, 0));

            Click(window, At(2, 2), button: MouseButton.Right);
            Assert.That(requests[^1].Kind, Is.EqualTo(WorksheetSelectionKind.Cell));
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("C3"));
            AssertRanges(preview, (2, 2, 2, 2));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies different gestures can be disabled without affecting plain cell navigation.</summary>
    [AvaloniaTest]
    public void GestureMasksLeavePlainArrowAndClickFunctional()
    {
        using var workbook = CreateWorkbook();
        var options = new WorkbookCommandOptions
        {
            WorksheetKeyboardShortcuts = WorksheetKeyboardShortcut.ArrowKeys,
            WorksheetMouseSelectionGestures = WorksheetMouseSelectionGesture.None,
        };
        var (window, preview, grid) = ShowPreview(workbook, options);
        try
        {
            var geometry = workbook.ReadWorksheetPreview(Sheet, 0, 0, 5, 5);
            Point At(int row, int column) => CellCenter(window, grid, geometry, row, column);
            Drag(window, At(1, 1), At(3, 3));
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("B2"));
            AssertRanges(preview, (1, 1, 1, 1));
            Click(window, At(4, 4), RawInputModifiers.Control);
            AssertRanges(preview, (1, 1, 1, 1));
            Press(window, Key.Right, PhysicalKey.ArrowRight, RawInputModifiers.Shift);
            Press(window, Key.Down, PhysicalKey.ArrowDown, RawInputModifiers.Control);
            Press(window, Key.PageDown, PhysicalKey.PageDown, RawInputModifiers.Control);
            Assert.That(preview.SelectedWorksheet, Is.EqualTo(Sheet));
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("B2"));

            Press(window, Key.Right, PhysicalKey.ArrowRight);
            Assert.That(preview.ActiveCellAddress, Is.EqualTo("C2"));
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
        workbook.WriteCellValue(Sheet, 4, 4, "Extent");
        workbook.AddSheet("Details");
        return workbook;
    }

    private static (Window Window, WorksheetPreviewControl Preview, Control Grid) ShowPreview(OpenXmlExcelDataOperations workbook,
        WorkbookCommandOptions? options = null)
    {
        var preview = new WorksheetPreviewControl
        {
            Workbook = workbook,
            CommandOptions = options ?? new WorkbookCommandOptions(),
            Background = Brushes.White,
            SelectionBrush = Brushes.Blue,
        };
        var window = new Window { Width = 620, Height = 320, Content = preview };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        var grid = preview.GetVisualDescendants().OfType<Control>().Single(child => child.Name == "WorksheetGrid");
        return (window, preview, grid);
    }

    private static void AssertRanges(WorksheetPreviewControl preview, params (int Top, int Left, int Bottom, int Right)[] expected) =>
        Assert.That(preview.SelectedRanges.Select(range => (range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn)),
            Is.EqualTo(expected));

    private static Point CellCenter(Window window, Control grid, OpenXmlWorksheetPreview geometry, int row, int column)
    {
        var x = HeaderWidth + geometry.ColumnWidths.Take(column).Sum() + geometry.ColumnWidths[column] / 2;
        var y = HeaderHeight + geometry.RowHeights.Take(row).Sum() + geometry.RowHeights[row] / 2;
        return grid.TranslatePoint(new Point(x, y), window) ?? throw new AssertionException("The grid is not attached.");
    }

    private static Color ReadPixel(ILockedFramebuffer pixels, Point point)
    {
        var offset = (int)point.Y * pixels.RowBytes + (int)point.X * 4;
        var red = Marshal.ReadByte(pixels.Address, offset);
        var green = Marshal.ReadByte(pixels.Address, offset + 1);
        var blue = Marshal.ReadByte(pixels.Address, offset + 2);
        return Color.FromRgb(red, green, blue);
    }

    private static void Drag(Window window, Point start, Point end, RawInputModifiers modifiers = RawInputModifiers.None)
    {
        window.MouseDown(start, MouseButton.Left, modifiers);
        window.MouseMove(end, modifiers | RawInputModifiers.LeftMouseButton);
        window.MouseUp(end, MouseButton.Left, modifiers);
        Dispatcher.UIThread.RunJobs();
    }

    private static void Click(Window window, Point point, RawInputModifiers modifiers = RawInputModifiers.None,
        MouseButton button = MouseButton.Left)
    {
        window.MouseDown(point, button, modifiers);
        window.MouseUp(point, button, modifiers);
        Dispatcher.UIThread.RunJobs();
    }

    private static void Press(Window window, Key key, PhysicalKey physicalKey, RawInputModifiers modifiers = RawInputModifiers.None)
    {
        window.KeyPress(key, modifiers, physicalKey, null);
        window.KeyRelease(key, modifiers, physicalKey, null);
        Dispatcher.UIThread.RunJobs();
    }
}
