using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Headless.NUnit;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using NUnit.Framework;
using SpreadsheetPreviewSample;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the demo's command categories, action binding and localization.</summary>
[SetUICulture("en-US")]
public sealed class WorkbookCommandRibbonTests
{
    /// <summary>Verifies navigation and actual editing through the ribbon, with a matching View menu toggle.</summary>
    [AvaloniaTest]
    public void RibbonSwitchesPagesAndRunsCellAndWorksheetCommandsWithTheMenu()
    {
        var window = ShowWorkbookWindow(width: 520);
        try
        {
            Assert.That(window.ClientSize.Width, Is.EqualTo(520));
            var ribbon = Find<TabControl>(window, "WorkbookCommandRibbon");
            Assert.That(ribbon.Items.OfType<TabItem>().Select(item => item.Header),
                Is.EqualTo(new[] { "Workbook", "Cells", "Worksheet" }));
            Assert.That(ribbon.SelectedItem, Is.SameAs(Find<TabItem>(ribbon, "WorkbookCommandsPage")));
            Assert.That(Find<Button>(ribbon, "SaveWorkbookTool").IsEffectivelyVisible, Is.True);
            var recalculate = Find<Button>(ribbon, "RecalculateWorkbookTool");
            var recalculatePoint = recalculate.TranslatePoint(new Point(recalculate.Bounds.Width / 2,
                recalculate.Bounds.Height / 2), window) ?? throw new AssertionException("Recalculate is not attached.");
            Assert.That(new Rect(window.ClientSize).Contains(recalculatePoint), Is.True);
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var workbook = preview.Workbook ?? throw new AssertionException("The workbook is not open.");

            SelectPage(window, ribbon, "CellCommandsPage");
            var input = Find<TextBox>(window, "CellInput");
            Assert.That(input.Focus(), Is.True);
            window.KeyTextInput("42");
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            window.KeyRelease(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            Dispatcher.UIThread.RunJobs();
            Assert.That(workbook.LookupCellValueAsObject("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), Is.EqualTo(42.0));

            var clear = Find<Button>(ribbon, "ClearCellTool");
            Assert.That(clear.IsEnabled, Is.True);
            Click(window, clear);
            Assert.That(workbook.LookupCellValueAsObject("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly), Is.Null);

            SelectPage(window, ribbon, "WorksheetCommandsPage");
            var toggle = Find<ToggleButton>(ribbon, "ShowWorksheetTabsTool");
            var tabs = Find<TabStrip>(preview, "WorksheetTabs");
            var menu = Find<Menu>(window, "WorkbookMenu");
            var view = menu.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "_View"));
            var showTabs = view.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "_Worksheet tabs"));
            Assert.That(toggle.IsChecked, Is.True);
            Assert.That(tabs.IsEffectivelyVisible, Is.True);

            Click(window, toggle);
            Assert.That(tabs.IsEffectivelyVisible, Is.False);
            Assert.That(showTabs.IsChecked, Is.False);
            Click(window, view);
            Click(window, showTabs);
            Assert.That(tabs.IsEffectivelyVisible, Is.True);
            Assert.That(toggle.IsChecked, Is.True);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies ribbon action availability follows the selection and worksheet protection.</summary>
    [AvaloniaTest]
    public void CellCommandsFollowHeaderSelectionAndAProtectedLockedCell()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var ribbon = Find<TabControl>(window, "WorkbookCommandRibbon");
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var grid = Find<Control>(preview, "WorksheetGrid");
            SelectPage(window, ribbon, "CellCommandsPage");
            AssertCellCommands(ribbon, copy: true, paste: true, clear: true, format: true);

            Click(window, grid, new Point(20, 34));
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Row));
            AssertCellCommands(ribbon, copy: false, paste: false, clear: false, format: false);

            Click(window, grid, new Point(75, 34));
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Cell));
            SelectPage(window, ribbon, "WorksheetCommandsPage");
            Click(window, Find<Button>(ribbon, "WorksheetProtectionTool"));
            var protection = window.OwnedWindows.Single(child => child.Title == "Worksheet protection · Sheet1");
            Click(protection, Find<CheckBox>(protection, "ProtectWorksheet"));
            var ok = protection.GetVisualDescendants().OfType<Button>().Single(button => Equals(button.Content, "OK"));
            Click(protection, ok);
            Assert.That(preview.Workbook!.IsProtectedSheet("Sheet1"), Is.True);

            SelectPage(window, ribbon, "CellCommandsPage");
            AssertCellCommands(ribbon, copy: true, paste: false, clear: false, format: false);

            var workbook = preview.Workbook!;
            var permissions = workbook.GetWorksheetAllowedActions("Sheet1")!.Value;
            workbook.SetWorksheetAllowedActions("Sheet1", permissions | ExcelWorksheetAllowedActions.FormatCells);
            preview.Refresh();
            preview.SelectCell(0, 1);
            Dispatcher.UIThread.RunJobs();
            AssertCellCommands(ribbon, copy: true, paste: false, clear: false, format: true);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies localized page headings and tooltips while the workbook still owns sheet names.</summary>
    [AvaloniaTest, SetUICulture("de-DE")]
    public void RibbonUsesGermanPageNamesAndTooltips()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var ribbon = Find<TabControl>(window, "WorkbookCommandRibbon");
            Assert.That(ribbon.Items.OfType<TabItem>().Select(item => item.Header),
                Is.EqualTo(new[] { "Arbeitsmappe", "Zellen", "Blatt" }));
            Assert.That(ToolTip.GetTip(Find<Button>(ribbon, "NewWorkbookTool")), Is.EqualTo("Neue Arbeitsmappe"));

            SelectPage(window, ribbon, "CellCommandsPage");
            Assert.That(ToolTip.GetTip(Find<Button>(ribbon, "FormatCellTool")), Is.EqualTo("Zellen formatieren"));
            Assert.That(Find<WorksheetPreviewControl>(window, "WorkbookGrid").SelectedWorksheet, Is.EqualTo("Sheet1"));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    private static void AssertCellCommands(TabControl ribbon, bool copy, bool paste, bool clear, bool format)
    {
        using (Assert.EnterMultipleScope())
        {
            Assert.That(Find<Button>(ribbon, "CopyCellTool").IsEnabled, Is.EqualTo(copy));
            Assert.That(Find<Button>(ribbon, "PasteCellTool").IsEnabled, Is.EqualTo(paste));
            Assert.That(Find<Button>(ribbon, "ClearCellTool").IsEnabled, Is.EqualTo(clear));
            Assert.That(Find<Button>(ribbon, "FormatCellTool").IsEnabled, Is.EqualTo(format));
        }
    }

    private static WorkbookWindow ShowWorkbookWindow(double? width = null)
    {
        var window = new WorkbookWindow();
        if (width is { } value)
            window.Width = value;
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    private static void SelectPage(Window window, TabControl ribbon, string name)
    {
        var page = Find<TabItem>(ribbon, name);
        Click(window, page);
        Assert.That(ribbon.SelectedItem, Is.SameAs(page));
    }

    private static T Find<T>(Control parent, string name) where T : Control =>
        parent.GetVisualDescendants().OfType<T>().Single(child => child.Name == name);

    private static void Click(Window window, Control control, Point? position = null)
    {
        var center = position ?? new Point(control.Bounds.Width / 2, control.Bounds.Height / 2);
        var point = control.TranslatePoint(center, window) ?? throw new AssertionException("The action is not attached.");
        window.MouseDown(point, MouseButton.Left);
        window.MouseUp(point, MouseButton.Left);
        Dispatcher.UIThread.RunJobs();
    }

    private static void CloseWithoutSaving(WorkbookWindow window)
    {
        foreach (var dialog in window.OwnedWindows.ToArray())
            dialog.Close();
        Dispatcher.UIThread.RunJobs();
        window.Close();
        Dispatcher.UIThread.RunJobs();
        foreach (var warning in window.OwnedWindows.ToArray())
            warning.Close(DocumentChoice.Discard);
        Dispatcher.UIThread.RunJobs();
    }
}
