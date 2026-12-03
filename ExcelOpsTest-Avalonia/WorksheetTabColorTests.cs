using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Headless.NUnit;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using NUnit.Framework;
using SpreadsheetPreviewSample;
using DrawingColor = System.Drawing.Color;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the worksheet tab color command from the demo's tab context menu.</summary>
[SetUICulture("en-US")]
public sealed class WorksheetTabColorTests
{
    private const string ActiveSheet = "Sheet1";
    private const string TargetSheet = "Details";

    /// <summary>Verifies a tab color targets the clicked sheet, survives serialization, and can be canceled or cleared.</summary>
    [AvaloniaTest]
    public void TabColorAppliesOnlyToTheClickedWorksheetAndSupportsCancelAndRemove()
    {
        var activeColor = DrawingColor.FromArgb(177, 88, 23);
        var chosenColor = DrawingColor.FromArgb(50, 118, 178);
        var document = DemoWorkbook.Create();
        document.AddWorksheet(TargetSheet);
        document.SetWorksheetProtection(TargetSheet, isProtected: true, selectLockedCells: true, selectUnlockedCells: true);
        document.Workbook.SetWorksheetTabColor(ActiveSheet, new ExcelStyleColor(activeColor));
        var window = ShowWorkbook(document);
        try
        {
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var tabs = Find<TabStrip>(preview, "WorksheetTabs");
            preview.SelectCell(1, 1);
            Dispatcher.UIThread.RunJobs();
            AssertActiveSelection(preview);
            Assert.That(TabSwatchColor(tabs, 0), Is.EqualTo(ToAvaloniaColor(activeColor)));
            Assert.That(TabSwatchColor(tabs, 1), Is.Null);

            var dialog = OpenColorDialog(window, tabs);
            AssertActiveSelection(preview);
            var apply = Find<Button>(dialog, "ApplyWorksheetTabColor");
            SetHexColor(dialog, "#GG5500");
            Assert.That(apply.IsEnabled, Is.False);
            SetHexColor(dialog, "#3276B2");
            Assert.That(apply.IsEnabled, Is.True);
            Click(dialog, apply);
            AssertActiveSelection(preview);
            AssertColors(document.Workbook, activeColor, chosenColor);
            AssertColorsAfterReopening(document.Workbook, activeColor, chosenColor);
            Assert.That(TabSwatchColor(tabs, 0), Is.EqualTo(ToAvaloniaColor(activeColor)));
            Assert.That(TabSwatchColor(tabs, 1), Is.EqualTo(ToAvaloniaColor(chosenColor)));

            dialog = OpenColorDialog(window, tabs);
            SetHexColor(dialog, "#AA4411");
            Click(dialog, ButtonWithCaption(dialog, "Cancel"));
            AssertActiveSelection(preview);
            AssertColors(document.Workbook, activeColor, chosenColor);
            Assert.That(TabSwatchColor(tabs, 1), Is.EqualTo(ToAvaloniaColor(chosenColor)));

            dialog = OpenColorDialog(window, tabs);
            Click(dialog, ButtonWithCaption(dialog, "No color"));
            AssertActiveSelection(preview);
            AssertColors(document.Workbook, activeColor, null);
            AssertColorsAfterReopening(document.Workbook, activeColor, null);
            Assert.That(TabSwatchColor(tabs, 1), Is.Null);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies global and context-specific command restrictions only affect the named tab color action.</summary>
    [AvaloniaTest]
    public void CommandMasksOmitTabColorButKeepTheOtherWorksheetActions()
    {
        var policies = new[]
        {
            new WorkbookCommandOptions { AllowedCommands = WorkbookCommand.All & ~WorkbookCommand.ChangeWorksheetTabColor },
            new WorkbookCommandOptions { ContextMenuCommands = WorkbookCommand.All & ~WorkbookCommand.ChangeWorksheetTabColor },
        };
        foreach (var policy in policies)
        {
            var document = DemoWorkbook.Create();
            document.AddWorksheet(TargetSheet);
            var window = ShowWorkbook(document, policy);
            try
            {
                var tabs = Find<TabStrip>(window, "WorksheetTabs");
                var menu = OpenTabMenu(window, tabs);
                var actions = menu.Items.OfType<MenuItem>().ToArray();
                Assert.That(actions.Select(item => item.Name), Does.Not.Contain("WorksheetTabColorMenuItem"));
                Assert.That(actions.Select(item => item.Header), Does.Contain("Rename worksheet").And.Contain("Delete worksheet"));
                Assert.That(Find<Button>(window, "WorksheetAddButton").IsEffectivelyEnabled, Is.True);
                menu.Close();
            }
            finally
            {
                CloseWithoutSaving(window);
            }
        }
    }

    private static WorkbookWindow ShowWorkbook(DemoWorkbook document, WorkbookCommandOptions? policy = null)
    {
        var window = new WorkbookWindow(new WorkbookWindows(policy), document);
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    private static void AssertActiveSelection(WorksheetPreviewControl preview)
    {
        Assert.That(preview.SelectedWorksheet, Is.EqualTo(ActiveSheet));
        Assert.That(preview.ActiveCellAddress, Is.EqualTo("B2"));
    }

    private static void AssertColors(OpenXmlExcelDataOperations workbook, DrawingColor active, DrawingColor? target)
    {
        var colors = workbook.GetWorksheetPreviewTabColors();
        Assert.That(colors[ActiveSheet].ToArgb(), Is.EqualTo(active.ToArgb()));
        if (target is { } color)
            Assert.That(colors[TargetSheet].ToArgb(), Is.EqualTo(color.ToArgb()));
        else
            Assert.That(colors.ContainsKey(TargetSheet), Is.False);
    }

    private static void AssertColorsAfterReopening(OpenXmlExcelDataOperations workbook, DrawingColor active, DrawingColor? target)
    {
        using var buffer = new MemoryStream();
        workbook.SaveCopyTo(buffer, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook: false);
        using var reloaded = new OpenXmlExcelDataOperations(buffer.ToArray(),
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly));
        AssertColors(reloaded, active, target);
    }

    private static ContextMenu OpenTabMenu(Window window, TabStrip tabs)
    {
        var target = TabAt(tabs, 1);
        Click(window, target, MouseButton.Right);
        var menu = target.ContextMenu ?? throw new AssertionException("The tab context menu is missing.");
        Assert.That(menu.IsOpen, Is.True);
        return menu;
    }

    private static Window OpenColorDialog(WorkbookWindow window, TabStrip tabs)
    {
        var menu = OpenTabMenu(window, tabs);
        var color = menu.Items.OfType<MenuItem>().Single(item => item.Name == "WorksheetTabColorMenuItem");
        Click(window, color);
        return window.OwnedWindows.Single(child => child.Title == $"Tab color · {TargetSheet}");
    }

    private static void SetHexColor(Window dialog, string color)
    {
        var input = Find<TextBox>(dialog, "WorksheetTabColorHex");
        Assert.That(input.IsFocused || input.Focus(), Is.True);
        input.SelectAll();
        dialog.KeyTextInput(color);
        Dispatcher.UIThread.RunJobs();
    }

    private static Color? TabSwatchColor(TabStrip tabs, int index) =>
        TabAt(tabs, index).GetVisualDescendants().OfType<Border>()
            .SingleOrDefault(border => border.Name == "WorksheetTabColorSwatch")?.Background is ISolidColorBrush brush
            ? brush.Color
            : null;

    private static Color ToAvaloniaColor(DrawingColor color) => Color.FromRgb(color.R, color.G, color.B);

    private static Button ButtonWithCaption(Window parent, string caption) =>
        parent.GetVisualDescendants().OfType<Button>().Single(button => Equals(button.Content, caption));

    private static T Find<T>(Control parent, string name) where T : Control =>
        parent.GetVisualDescendants().OfType<T>().Single(child => child.Name == name);

    private static TabStripItem TabAt(TabStrip tabs, int index) =>
        tabs.ContainerFromIndex(index) as TabStripItem ?? throw new AssertionException("The worksheet tab is missing.");

    private static void Click(Window window, Control control, MouseButton button = MouseButton.Left)
    {
        var center = new Point(control.Bounds.Width / 2, control.Bounds.Height / 2);
        var point = control.TranslatePoint(center, window) ?? throw new AssertionException("The action is not attached.");
        window.MouseDown(point, button);
        window.MouseUp(point, button);
        Dispatcher.UIThread.RunJobs();
    }

    private static void CloseWithoutSaving(WorkbookWindow window)
    {
        foreach (var dialog in window.OwnedWindows.ToArray())
            dialog.Close();
        Dispatcher.UIThread.RunJobs();
        window.Close();
        Dispatcher.UIThread.RunJobs();
        foreach (var dialog in window.OwnedWindows.ToArray())
            dialog.Close(DocumentChoice.Discard);
        Dispatcher.UIThread.RunJobs();
    }
}
