using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Windows.Input;
using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Data;
using Avalonia.Headless;
using Avalonia.Headless.NUnit;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Platform;
using Avalonia.Themes.Fluent;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using CellFormula = DocumentFormat.OpenXml.Spreadsheet.CellFormula;
using Color = Avalonia.Media.Color;
using Control = Avalonia.Controls.Control;
using SpreadsheetBorder = DocumentFormat.OpenXml.Spreadsheet.Border;

[assembly: AvaloniaTestApplication(typeof(CompuMaster.Excel.TestAvalonia.PreviewTestApplication))]

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Provides the themed application used by headless preview tests.</summary>
public sealed class PreviewTestApplication : Application
{
    /// <summary>Configures the application for headless tests.</summary>
    /// <returns>The configured application builder.</returns>
    public static AppBuilder BuildAvaloniaApp() => AppBuilder.Configure<PreviewTestApplication>()
        .UseSkia()
        .UseHeadless(new AvaloniaHeadlessPlatformOptions { UseHeadlessDrawing = false, FrameBufferFormat = PixelFormat.Rgba8888 });

    /// <inheritdoc/>
    public override void Initialize() => Styles.Add(new FluentTheme());
}

/// <summary>Exercises the preview in a shown headless Avalonia window.</summary>
[SetUICulture("en-US")]
public sealed class WorksheetPreviewControlTests
{
    private static readonly Color WorksheetFill = Color.FromRgb(255, 242, 173);

    /// <summary>Verifies German control chrome and statuses without translating names stored in the workbook.</summary>
    [AvaloniaTest, SetUICulture("de-DE")]
    public void GermanUiCultureLocalizesPreviewActionsAndKeepsWorksheetNames()
    {
        using var workbook = CreateWorkbook();
        var control = new WorksheetPreviewControl
        {
            AddWorksheetCommand = new CallbackCommand(_ => { }),
            RenameWorksheetCommand = new CallbackCommand(_ => { }),
            DeleteWorksheetCommand = new CallbackCommand(_ => { }),
        };
        var window = Show(control);
        try
        {
            var status = Find<TextBlock>(control, "WorksheetCellStatus");
            Assert.That(status.Text, Is.EqualTo("Keine Arbeitsmappe ausgewählt"));
            control.Workbook = workbook;
            Dispatcher.UIThread.RunJobs();

            var tabs = Find<TabStrip>(control, "WorksheetTabs");
            Assert.That(AutomationProperties.GetName(tabs), Is.EqualTo("Arbeitsblätter"));
            Assert.That(tabs.Items.Cast<string>(), Is.EqualTo(new[] { "Overview", "Details" }));
            var add = Find<Button>(control, "WorksheetAddButton");
            Assert.That(ToolTip.GetTip(add), Is.EqualTo("Arbeitsblatt hinzufügen"));

            var tab = tabs.ContainerFromIndex(0) as TabStripItem ?? throw new AssertionException("The Overview tab was not generated.");
            var menu = tab.ContextMenu ?? throw new AssertionException("The Overview tab has no action menu.");
            Assert.That(menu.Items.OfType<MenuItem>().Select(item => item.Header),
                Is.EqualTo(new[] { "Arbeitsblatt umbenennen", "Arbeitsblatt löschen" }));

            control.SelectCell(1, 2);
            Dispatcher.UIThread.RunJobs();
            Assert.That(status.Text, Does.Contain("Formelergebnis nicht verfügbar"));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Reports a broken shared-string reference and keeps other worksheets accessible.</summary>
    [AvaloniaTest]
    public void MissingSharedStringLeavesOtherWorksheetsAccessible()
    {
        using var workbook = CreateWorkbook(missingSharedString: true);
        var control = new WorksheetPreviewControl { Workbook = workbook };
        var window = Show(control);
        try
        {
            var status = Find<TextBlock>(control, "WorksheetCellStatus");
            Assert.That(status.Text, Is.EqualTo("The visible worksheet area could not be read."));

            control.SelectedWorksheet = "Details";
            Dispatcher.UIThread.RunJobs();
            Assert.That(status.Text, Does.Contain("Details heading"));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies visible sheet switching updates both a host binding and the viewport.</summary>
    [AvaloniaTest]
    public void SheetSelectionFlowsThroughBindingAndUpdatesTheVisibleCells()
    {
        using var workbook = CreateWorkbook();
        var control = new WorksheetPreviewControl { Workbook = workbook };
        var state = new SelectionState { SelectedWorksheet = "Overview" };
        using var binding = control.Bind(WorksheetPreviewControl.SelectedWorksheetProperty,
            new Binding(nameof(SelectionState.SelectedWorksheet)) { Source = state, Mode = BindingMode.TwoWay });
        var window = Show(control);
        try
        {
            var selector = Find<TabStrip>(control, "WorksheetTabs");
            var status = Find<TextBlock>(control, "WorksheetCellStatus");
            Assert.That(selector.Items.Cast<string>(), Is.EqualTo(new[] { "Overview", "Details" }));
            Assert.That(status.Text, Does.Contain("Overview heading"));

            selector.SelectedItem = "Details";
            Dispatcher.UIThread.RunJobs();
            Assert.That(state.SelectedWorksheet, Is.EqualTo("Details"));
            Assert.That(control.ActiveCellAddress, Is.EqualTo("A1"));
            Assert.That(status.Text, Does.Contain("Details heading"));

            state.SelectedWorksheet = "Overview";
            Dispatcher.UIThread.RunJobs();
            Assert.That(selector.SelectedItem, Is.EqualTo("Overview"));
            Assert.That(status.Text, Does.Contain("Overview heading"));

            control.ShowWorksheetTabs = false;
            Dispatcher.UIThread.RunJobs();
            Assert.That(selector.IsEffectivelyVisible, Is.False);
            state.SelectedWorksheet = "Details";
            Dispatcher.UIThread.RunJobs();
            Assert.That(status.Text, Does.Contain("Details heading"));

            control.ShowWorksheetTabs = true;
            Dispatcher.UIThread.RunJobs();
            Assert.That(selector.IsEffectivelyVisible, Is.True);
            Assert.That(selector.SelectedItem, Is.EqualTo("Details"));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies worksheet tab actions call the host with the intended worksheet.</summary>
    [AvaloniaTest]
    public void TabActionsInvokeTheHostForTheClickedWorksheet()
    {
        using var workbook = CreateWorkbook();
        var commands = new List<(string Action, object? Parameter)>();
        var control = new WorksheetPreviewControl
        {
            Workbook = workbook,
            AddWorksheetCommand = new CallbackCommand(parameter => commands.Add(("add", parameter))),
            RenameWorksheetCommand = new CallbackCommand(parameter => commands.Add(("rename", parameter))),
            DeleteWorksheetCommand = new CallbackCommand(parameter => commands.Add(("delete", parameter))),
        };
        var window = Show(control);
        try
        {
            var tabs = Find<TabStrip>(control, "WorksheetTabs");
            var add = Find<Button>(control, "WorksheetAddButton");
            Assert.That(tabs.IsEffectivelyVisible, Is.True);
            Assert.That(add.IsEffectivelyVisible, Is.True);
            var grid = Find<Control>(control, "WorksheetGrid");
            var tabOrigin = add.TranslatePoint(default, window) ?? throw new AssertionException("The tab row is not attached.");
            var gridOrigin = grid.TranslatePoint(default, window) ?? throw new AssertionException("The worksheet grid is not attached.");
            Assert.That(tabOrigin.Y, Is.GreaterThan(gridOrigin.Y));
            Click(window, add);

            var overviewTab = tabs.ContainerFromIndex(0) as TabStripItem
                ?? throw new AssertionException("The Overview tab was not generated.");
            Assert.That(overviewTab.Focus(), Is.True);
            Press(window, Key.Right, PhysicalKey.ArrowRight);
            Assert.That(control.SelectedWorksheet, Is.EqualTo("Details"));
            Press(window, Key.Left, PhysicalKey.ArrowLeft);
            Assert.That(control.SelectedWorksheet, Is.EqualTo("Overview"));
            Press(window, Key.Right, PhysicalKey.ArrowRight);

            var menu = overviewTab.ContextMenu ?? throw new AssertionException("The Overview tab has no action menu.");
            Click(window, overviewTab, MouseButton.Right);
            Assert.That(menu.IsOpen, Is.True);
            var rename = menu.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "Rename worksheet"));
            var delete = menu.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "Delete worksheet"));
            Click(window, rename);
            Click(window, overviewTab, MouseButton.Right);
            Assert.That(menu.IsOpen, Is.True);
            Click(window, delete);

            Assert.That(commands, Is.EqualTo(new (string, object?)[] { ("add", null), ("rename", "Overview"), ("delete", "Overview") }));
            Assert.That(control.SelectedWorksheet, Is.EqualTo("Details"));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies keyboard navigation, cached-result status and independent scrolling.</summary>
    [AvaloniaTest]
    public void KeyboardNavigationAndScrollingKeepAnAddressableActiveCell()
    {
        using var workbook = CreateWorkbook();
        var control = new WorksheetPreviewControl { Workbook = workbook };
        var window = Show(control);
        try
        {
            var grid = Find<Control>(control, "WorksheetGrid");
            var status = Find<TextBlock>(control, "WorksheetCellStatus");
            var vertical = Find<ScrollBar>(control, "WorksheetVerticalScrollBar");
            var horizontal = Find<ScrollBar>(control, "WorksheetHorizontalScrollBar");
            Assert.That(vertical.AllowAutoHide, Is.False);
            Assert.That(horizontal.AllowAutoHide, Is.False);
            Assert.That(vertical.Bounds.Width, Is.GreaterThanOrEqualTo(18));
            Assert.That(horizontal.Bounds.Height, Is.GreaterThanOrEqualTo(18));
            Assert.That(grid.Focus(), Is.True);
            Press(window, Key.Down, PhysicalKey.ArrowDown);
            Press(window, Key.Right, PhysicalKey.ArrowRight);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("B2"));
            Assert.That(status.Text, Does.Contain("North"));

            Press(window, Key.Right, PhysicalKey.ArrowRight);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("C2"));
            Assert.That(status.Text, Does.Contain("Formula result unavailable"));

            Assert.That(vertical.Maximum, Is.GreaterThan(80));
            Assert.That(horizontal.Maximum, Is.GreaterThan(12));
            vertical.Value = 80;
            horizontal.Value = 12;
            Dispatcher.UIThread.RunJobs();
            Assert.That(control.ActiveCellAddress, Is.EqualTo("C2"));

            Press(window, Key.Home, PhysicalKey.Home, RawInputModifiers.Control);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("A1"));
            Assert.That(vertical.Value, Is.Zero);
            Assert.That(horizontal.Value, Is.Zero);
            Assert.That(status.Text, Does.Contain("Overview heading"));

            Press(window, Key.End, PhysicalKey.End, RawInputModifiers.Control);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("Z121"));
            Assert.That(status.Text, Does.Contain("Last visible cell"));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies clearing and refreshing the preview leaves workbook lifetime with the host.</summary>
    [AvaloniaTest]
    public void ClearsAndReassignsTheWorkbookWithoutDisposingIt()
    {
        using var workbook = CreateWorkbook();
        using var replacement = CreateWorkbook("Replacement");
        var control = new WorksheetPreviewControl { Workbook = workbook };
        var window = Show(control);
        try
        {
            control.SelectedWorksheet = "Details";
            control.Refresh();
            Dispatcher.UIThread.RunJobs();
            Assert.That(control.SelectedWorksheet, Is.EqualTo("Details"));

            control.Workbook = null;
            Dispatcher.UIThread.RunJobs();
            Assert.That(control.ActiveCellAddress, Is.Null);
            Assert.That(Find<TabStrip>(control, "WorksheetTabs").Items, Is.Empty);
            Assert.That(workbook.GetWorksheetPreviewNames(), Does.Contain("Details"));

            control.Workbook = replacement;
            Dispatcher.UIThread.RunJobs();
            Assert.That(control.SelectedWorksheet, Is.EqualTo("Replacement"));
            Assert.That(control.ActiveCellAddress, Is.EqualTo("A1"));
            Assert.That(Find<TextBlock>(control, "WorksheetCellStatus").Text, Does.Contain("Replacement heading"));
        }
        finally
        {
            window.Close();
        }

        Assert.That(replacement.GetWorksheetPreviewNames(), Does.Contain("Replacement"));
    }

    /// <summary>Verifies the used-area default and full-grid navigation on an empty worksheet.</summary>
    [AvaloniaTest]
    public void FullGridAllowsSelectingUnusedCellsInAnEmptyWorksheet()
    {
        using var workbook = new OpenXmlExcelDataOperations((string?)null, ExcelDataOperationsBase.OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile));
        var control = new WorksheetPreviewControl { Workbook = workbook };
        var window = Show(control);
        try
        {
            var vertical = Find<ScrollBar>(control, "WorksheetVerticalScrollBar");
            var horizontal = Find<ScrollBar>(control, "WorksheetHorizontalScrollBar");
            Assert.That(control.ShowFullGrid, Is.False);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("A1"));
            Assert.That(vertical.Maximum, Is.Zero);
            Assert.That(horizontal.Maximum, Is.Zero);
            Assert.Throws<ArgumentOutOfRangeException>(() => control.SelectCell(1, 1));

            control.ShowFullGrid = true;
            Dispatcher.UIThread.RunJobs();
            control.SelectCell(1, 1);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("B2"));

            control.SelectCell(1048575, 16383);
            Dispatcher.UIThread.RunJobs();
            Assert.That(control.ActiveCellAddress, Is.EqualTo("XFD1048576"));
            Assert.That(vertical.Value, Is.EqualTo(1048575));
            Assert.That(horizontal.Value, Is.EqualTo(16383));

            control.ShowFullGrid = false;
            Dispatcher.UIThread.RunJobs();
            Assert.That(control.ActiveCellAddress, Is.EqualTo("A1"));
            Assert.That(vertical.Maximum, Is.Zero);
            Assert.That(horizontal.Maximum, Is.Zero);
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies real Skia output includes styles, selection, cell text and row labels.</summary>
    [AvaloniaTest]
    public void RendersAnActualFrameWithTheConfiguredSelectionColor()
    {
        using var workbook = CreateWorkbook();
        var selectionColor = Color.FromRgb(193, 36, 117);
        var textColor = Color.FromRgb(10, 43, 203);
        var control = new WorksheetPreviewControl
        {
            Workbook = workbook,
            SelectionBrush = new SolidColorBrush(selectionColor),
            Foreground = new SolidColorBrush(textColor),
            FontSize = 20,
        };
        var window = Show(control);
        try
        {
            var grid = Find<Control>(control, "WorksheetGrid");
            using var frame = CaptureFrame(window);
            AssertFrame(window, grid, frame, selectionColor, textColor);
            var outputPath = Environment.GetEnvironmentVariable("COMPUMASTER_EXCEL_AVALONIA_TEST_FRAME");
            if (!string.IsNullOrWhiteSpace(outputPath))
                frame.Save(outputPath, new PngBitmapEncoderOptions());

            window.SetRenderScaling(1.25);
            Dispatcher.UIThread.RunJobs();
            using var scaled = CaptureFrame(window);
            Assert.That(scaled.PixelSize.Width, Is.GreaterThan(frame.PixelSize.Width));
            AssertFrame(window, grid, scaled, selectionColor, textColor);
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies optional conditional fills in rendered cells and recalculation-free refresh after a value change.</summary>
    [AvaloniaTest]
    public void RendersConditionalFillsOnlyWhenEnabledAndRefreshesThemAfterEdits()
    {
        const string sheet = "Sheet1";
        using var workbook = new OpenXmlExcelDataOperations((string?)null, ExcelDataOperationsBase.OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite));
        var firstCell = new ExcelCell(sheet, "A1", ExcelCell.ValueTypes.All);
        var fill = Color.FromRgb(243, 145, 37);
        workbook.WriteRangeValues(firstCell, new object[,] { { 7 }, { 12 } });
        workbook.SetConditionalFormattingRule(new ExcelRange(sheet, "A1:A2"), new ExcelConditionalRule
        {
            Type = "cellIs",
            Comparison = ExcelRuleOperator.GreaterThan,
            Formula1 = "10",
            Formatting = new ExcelCellFormatting { FillColor = System.Drawing.Color.FromArgb(fill.R, fill.G, fill.B) },
        });
        var rowHeight = workbook.ReadWorksheetPreview(sheet, 0, 0, 2, 1).RowHeights[0];
        var control = new WorksheetPreviewControl { Workbook = workbook };
        var window = Show(control);
        try
        {
            var grid = Find<Control>(control, "WorksheetGrid");
            var origin = grid.TranslatePoint(default, window) ?? throw new AssertionException("The worksheet grid is not attached.");
            var scale = window.RenderScaling;
            PixelRect FillRegion(double rowTop) => new(
                (int)((origin.X + WorksheetPreviewGrid.RowHeaderWidth + 4) * scale),
                (int)((origin.Y + WorksheetPreviewGrid.ColumnHeaderHeight + rowTop + 3) * scale),
                (int)(20 * scale), (int)(6 * scale));

            void AssertFills(bool first, bool second)
            {
                Dispatcher.UIThread.RunJobs();
                using var frame = CaptureFrame(window);
                Assert.That(ContainsOpaqueColor(frame, fill, FillRegion(0)), Is.EqualTo(first), "A1 fill");
                Assert.That(ContainsOpaqueColor(frame, fill, FillRegion(rowHeight)), Is.EqualTo(second), "A2 fill");
            }

            Assert.That(control.ShowConditionalFormatting, Is.False);
            AssertFills(false, false);
            control.SelectCell(1, 0);

            control.ShowConditionalFormatting = true;
            AssertFills(false, true);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("A2"));

            workbook.WriteRangeValues(firstCell, new object[,] { { 11 }, { 8 } });
            control.Refresh();
            AssertFills(true, false);
            Assert.That(control.ActiveCellAddress, Is.EqualTo("A2"));

            control.ShowConditionalFormatting = false;
            AssertFills(false, false);
        }
        finally
        {
            window.Close();
        }
    }

    private static WriteableBitmap CaptureFrame(Window window) => window.CaptureRenderedFrame()
        ?? throw new AssertionException("Avalonia produced no preview frame.");

    private static void AssertFrame(Window window, Control grid, WriteableBitmap frame, Color selectionColor, Color textColor)
    {
        Assert.That(ContainsOpaqueColor(frame, WorksheetFill), Is.True);
        Assert.That(ContainsOpaqueColor(frame, selectionColor), Is.True);
        var origin = grid.TranslatePoint(default, window) ?? throw new AssertionException("The worksheet grid is not attached.");
        var scale = window.RenderScaling;
        PixelRect Region(double left, double top, double width, double height) => new(
            (int)((origin.X + left) * scale), (int)((origin.Y + top) * scale), (int)(width * scale), (int)(height * scale));

        Assert.That(ContainsOpaqueColor(frame, textColor, Region(62, 27, 115, 14), tolerance: 40),
            Is.True, "The first cell should show its text inside a standard row.");
        Assert.That(ContainsOpaqueColor(frame, textColor, Region(9, 27, 38, 14), tolerance: 40),
            Is.True, "The row header should show its number inside a standard row.");
    }

    private static bool ContainsOpaqueColor(WriteableBitmap bitmap, Color color, PixelRect? bounds = null, int tolerance = 0)
    {
        using var pixels = bitmap.Lock();
        Assert.That(pixels.Format, Is.EqualTo(PixelFormat.Rgba8888));
        var row = new byte[pixels.RowBytes];
        var area = bounds ?? new PixelRect(pixels.Size);
        for (var y = area.Y; y < area.Bottom; y++)
        {
            Marshal.Copy(IntPtr.Add(pixels.Address, y * pixels.RowBytes), row, 0, row.Length);
            for (var x = area.X * 4; x < area.Right * 4; x += 4)
            {
                if (row[x + 3] == byte.MaxValue && Math.Abs(row[x] - color.R) <= tolerance &&
                    Math.Abs(row[x + 1] - color.G) <= tolerance && Math.Abs(row[x + 2] - color.B) <= tolerance)
                    return true;
            }
        }

        return false;
    }

    private static Window Show(WorksheetPreviewControl control)
    {
        var window = new Window { Width = 480, Height = 250, Content = control };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    private static T Find<T>(Control parent, string name) where T : Control =>
        parent.GetVisualDescendants().OfType<T>().Single(child => child.Name == name);

    private static void Click(Window window, Control control, MouseButton button = MouseButton.Left)
    {
        var center = new Point(control.Bounds.Width / 2, control.Bounds.Height / 2);
        var point = control.TranslatePoint(center, window) ?? throw new AssertionException("The action is not attached.");
        window.MouseDown(point, button);
        window.MouseUp(point, button);
        Dispatcher.UIThread.RunJobs();
    }

    private static void Press(Window window, Key key, PhysicalKey physicalKey,
        RawInputModifiers modifiers = RawInputModifiers.None)
    {
        window.KeyPress(key, modifiers, physicalKey, null);
        window.KeyRelease(key, modifiers, physicalKey, null);
        Dispatcher.UIThread.RunJobs();
    }

    private static OpenXmlExcelDataOperations CreateWorkbook(string overview = "Overview", bool missingSharedString = false)
    {
        using var stream = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            var part = document.AddWorkbookPart();
            var sheets = new Sheets();
            part.Workbook = new Workbook(sheets);
            var styles = part.AddNewPart<WorkbookStylesPart>();
            styles.Stylesheet = new Stylesheet(
                new Fonts(new Font()) { Count = 1U },
                new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
                    new Fill(new PatternFill(new ForegroundColor { Rgb = $"FF{WorksheetFill.R:X2}{WorksheetFill.G:X2}{WorksheetFill.B:X2}" })
                        { PatternType = PatternValues.Solid })) { Count = 3U },
                new Borders(new SpreadsheetBorder()) { Count = 1U },
                new CellStyleFormats(new CellFormat()) { Count = 1U },
                new CellFormats(new CellFormat(), new CellFormat { FillId = 2U, ApplyFill = true }) { Count = 2U });
            var heading = missingSharedString
                ? new Cell(new CellValue("0")) { CellReference = "A1", DataType = CellValues.SharedString }
                : TextCell("A1", $"{overview} heading");
            heading.StyleIndex = 1U;
            AddSheet(part, sheets, overview, new SheetData(
                new Row(heading) { RowIndex = 1U },
                new Row(TextCell("B2", "North"), new Cell(new CellFormula("1+1")) { CellReference = "C2" }) { RowIndex = 2U },
                new Row(TextCell("Z121", "Last visible cell")) { RowIndex = 121U }));
            AddSheet(part, sheets, "Details", new SheetData(
                new Row(TextCell("A1", "Details heading")) { RowIndex = 1U }));
        }

        return new OpenXmlExcelDataOperations(stream.ToArray(),
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));
    }

    private static void AddSheet(WorkbookPart part, Sheets sheets, string name, SheetData data)
    {
        var worksheetPart = part.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new Worksheet(new SheetFormatProperties { DefaultRowHeight = 15, DefaultColumnWidth = 19 }, data);
        sheets.AppendChild(new Sheet { Name = name, Id = part.GetIdOfPart(worksheetPart),
            SheetId = (uint)sheets.ChildElements.Count + 1U });
    }

    private static Cell TextCell(string address, string value) => new(new InlineString(new Text(value)))
    {
        CellReference = address,
        DataType = CellValues.InlineString,
    };

    private sealed class CallbackCommand(Action<object?> run) : ICommand
    {
        public event EventHandler? CanExecuteChanged { add { } remove { } }
        public bool CanExecute(object? parameter) => true;
        public void Execute(object? parameter) => run(parameter);
    }

    /// <summary>Provides the host's two-way worksheet selection.</summary>
    public sealed class SelectionState : INotifyPropertyChanged
    {
        private string? _selectedWorksheet;

        /// <inheritdoc/>
        public event PropertyChangedEventHandler? PropertyChanged;

        /// <summary>Gets or sets the visible worksheet requested by the host.</summary>
        public string? SelectedWorksheet
        {
            get => _selectedWorksheet;
            set
            {
                if (_selectedWorksheet == value)
                    return;
                _selectedWorksheet = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(SelectedWorksheet)));
            }
        }
    }
}
