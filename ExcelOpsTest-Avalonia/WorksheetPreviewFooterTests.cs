using System.Runtime.InteropServices;
using System.Windows.Input;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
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
using DrawingColor = System.Drawing.Color;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the worksheet tab bar and scrollbar in the shared footer.</summary>
public sealed class WorksheetPreviewFooterTests
{
    /// <summary>Verifies navigation and add actions share a footer row with the horizontal scrollbar.</summary>
    [AvaloniaTest]
    public void FooterNavigationAndAddShareTheScrollbarRow()
    {
        using var workbook = CreateWorkbook("Summary", "Details");
        var addInvocations = 0;
        var preview = new WorksheetPreviewControl
        {
            Workbook = workbook,
            AddWorksheetCommand = new CallbackCommand(() => addInvocations++),
            ShowCellStatus = false,
        };
        var window = Show(preview);
        try
        {
            var tabs = Find<TabStrip>(preview, "WorksheetTabs");
            var previous = Find<Button>(preview, "WorksheetPreviousButton");
            var next = Find<Button>(preview, "WorksheetNextButton");
            var add = Find<Button>(preview, "WorksheetAddButton");
            var scrollbar = Find<ScrollBar>(preview, "WorksheetHorizontalScrollBar");
            var status = Find<TextBlock>(preview, "WorksheetCellStatus");
            Assert.That(tabs.Items.Cast<string>(), Is.EqualTo(new[] { "Summary", "Details" }));
            Assert.That(previous.IsEnabled, Is.False);
            Assert.That(next.IsEnabled, Is.True);
            Assert.That(status.IsEffectivelyVisible, Is.False);

            var detailsTab = tabs.ContainerFromIndex(1) ?? throw new AssertionException("Details tab was not displayed.");
            var detailsRight = detailsTab.TranslatePoint(new Point(detailsTab.Bounds.Width, 0), window)!.Value.X;
            var addLeft = add.TranslatePoint(default, window)!.Value.X;
            Assert.That(addLeft - detailsRight, Is.InRange(0, 10), "The add button belongs beside the last tab.");
            Assert.That(Center(scrollbar, window).Y, Is.EqualTo(Center(add, window).Y).Within(1));

            Click(window, next);
            Assert.That(preview.SelectedWorksheet, Is.EqualTo("Details"));
            Assert.That(next.IsEnabled, Is.False);
            Click(window, previous);
            Assert.That(preview.SelectedWorksheet, Is.EqualTo("Summary"));
            Click(window, add);
            Assert.That(addInvocations, Is.EqualTo(1));

            var originalWidth = scrollbar.Bounds.Width;
            preview.ShowWorksheetTabs = false;
            Dispatcher.UIThread.RunJobs();
            Assert.That(tabs.IsEffectivelyVisible, Is.False);
            Assert.That(scrollbar.IsEffectivelyVisible, Is.True);
            Assert.That(scrollbar.Bounds.Width, Is.GreaterThan(originalWidth));
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies long tab lists scroll independently of the worksheet viewport.</summary>
    [AvaloniaTest]
    public void LongTabListsKeepTheWorksheetScrollbarUsable()
    {
        var names = Enumerable.Range(1, 10).Select(index => $"Report worksheet {index:00}").ToArray();
        using var workbook = CreateWorkbook(names);
        var preview = new WorksheetPreviewControl { Workbook = workbook, ShowFullGrid = true };
        var window = Show(preview);
        try
        {
            var tabsScroll = Find<ScrollViewer>(preview, "WorksheetTabScrollViewer");
            var scrollbar = Find<ScrollBar>(preview, "WorksheetHorizontalScrollBar");
            Assert.That(tabsScroll.Extent.Width, Is.GreaterThan(tabsScroll.Viewport.Width));
            Assert.That(scrollbar.Bounds.Width, Is.GreaterThan(120));
            Assert.That(scrollbar.IsEnabled, Is.True);

            preview.SelectedWorksheet = names[^1];
            Dispatcher.UIThread.RunJobs();
            Assert.That(tabsScroll.Offset.X, Is.GreaterThan(0));
            Assert.That(scrollbar.Value, Is.Zero);
        }
        finally
        {
            window.Close();
        }
    }

    /// <summary>Verifies saved RGB and tinted theme colors are resolved and painted on their own worksheet tabs.</summary>
    [AvaloniaTest]
    public void SavedWorksheetTabColorsAreResolvedAndRendered()
    {
        var direct = DrawingColor.FromArgb(188, 42, 91);
        var tinted = DrawingColor.FromArgb(128, 128, 128);
        using var draft = CreateWorkbook("Direct", "Themed", "Plain");
        draft.SetThemeColors(new Dictionary<ExcelThemeColorSlot, DrawingColor> { [ExcelThemeColorSlot.Accent1] = DrawingColor.Black });
        draft.SetWorksheetTabColor("Direct", new ExcelStyleColor(direct));
        draft.SetWorksheetTabColor("Themed", new ExcelStyleColor(ExcelThemeColorSlot.Accent1, tint: 0.5));
        Assert.That(draft.GetWorksheetPreviewTabColors()["Themed"].ToArgb(), Is.EqualTo(tinted.ToArgb()));
        using var stream = new MemoryStream();
        draft.SaveCopyTo(stream, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook: false);

        using var workbook = new OpenXmlExcelDataOperations(stream.ToArray(),
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));
        var reloadedColors = workbook.GetWorksheetPreviewTabColors();
        Assert.That(reloadedColors.Keys, Is.EquivalentTo(new[] { "Direct", "Themed" }));
        Assert.That(reloadedColors["Direct"].ToArgb(), Is.EqualTo(direct.ToArgb()));
        Assert.That(reloadedColors["Themed"].ToArgb(), Is.EqualTo(tinted.ToArgb()));

        var preview = new WorksheetPreviewControl { Workbook = workbook };
        var window = Show(preview);
        try
        {
            var tabs = Find<TabStrip>(preview, "WorksheetTabs");
            var first = tabs.ContainerFromIndex(0) ?? throw new AssertionException("The Direct tab was not displayed.");
            var second = tabs.ContainerFromIndex(1) ?? throw new AssertionException("The Themed tab was not displayed.");
            var plain = tabs.ContainerFromIndex(2) ?? throw new AssertionException("The Plain tab was not displayed.");
            using var frame = window.CaptureRenderedFrame() ?? throw new AssertionException("Avalonia produced no preview frame.");
            using var pixels = frame.Lock();
            Assert.That(pixels.Format, Is.EqualTo(PixelFormat.Rgba8888));
            AssertPaintedColor(pixels, Center(Find<Border>(first, "WorksheetTabColorSwatch"), window), direct);
            AssertPaintedColor(pixels, Center(Find<Border>(second, "WorksheetTabColorSwatch"), window), tinted);
            Assert.That(plain.GetVisualDescendants().OfType<Border>().Any(border => border.Name == "WorksheetTabColorSwatch"), Is.False);
        }
        finally
        {
            window.Close();
        }
    }

    private static OpenXmlExcelDataOperations CreateWorkbook(params string[] names)
    {
        var workbook = new OpenXmlExcelDataOperations(file: null, ExcelDataOperationsBase.OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.DefaultBehaviourOnCreateFile));
        workbook.RenameWorksheet("Sheet1", names[0], updateFormulasAndReferences: true);
        foreach (var name in names.Skip(1))
            workbook.AddSheet(name);
        return workbook;
    }

    private static Window Show(WorksheetPreviewControl preview)
    {
        var window = new Window { Width = 620, Height = 320, Content = preview };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    private static T Find<T>(Control parent, string name) where T : Control =>
        parent.GetVisualDescendants().OfType<T>().Single(child => child.Name == name);

    private static Point Center(Control child, Window window) =>
        child.TranslatePoint(new Point(child.Bounds.Width / 2, child.Bounds.Height / 2), window)
        ?? throw new AssertionException("The child control is not attached to its window.");

    private static void Click(Window window, Control child)
    {
        var point = Center(child, window);
        window.MouseDown(point, MouseButton.Left);
        window.MouseUp(point, MouseButton.Left);
        Dispatcher.UIThread.RunJobs();
    }

    private static void AssertPaintedColor(ILockedFramebuffer pixels, Point point, DrawingColor color)
    {
        var offset = (int)point.Y * pixels.RowBytes + (int)point.X * 4;
        var actual = new byte[4];
        Marshal.Copy(IntPtr.Add(pixels.Address, offset), actual, 0, actual.Length);
        Assert.That(actual, Is.EqualTo(new[] { color.R, color.G, color.B, byte.MaxValue }));
    }

    private sealed class CallbackCommand(Action execute) : ICommand
    {
        public event EventHandler? CanExecuteChanged { add { } remove { } }
        public bool CanExecute(object? parameter) => true;
        public void Execute(object? parameter) => execute();
    }
}
