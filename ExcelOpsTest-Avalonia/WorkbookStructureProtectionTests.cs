using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Headless.NUnit;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CompuMaster.Excel.Avalonia;
using NUnit.Framework;
using SpreadsheetPreviewSample;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the distinct commands and effects of workbook and worksheet protection.</summary>
[SetUICulture("en-US")]
public sealed class WorkbookStructureProtectionTests
{
    /// <summary>Verifies structure protection blocks sheet management while leaving navigation and cell input available.</summary>
    [AvaloniaTest]
    public void ProtectingAndUnprotectingStructureChangesWorksheetManagement()
    {
        var document = DemoWorkbook.Create();
        document.AddWorksheet("Details");
        var window = ShowWorkbook(document);
        try
        {
            var ribbon = Find<TabControl>(window, "WorkbookCommandRibbon");
            var workbookPage = Find<TabItem>(ribbon, "WorkbookCommandsPage");
            Assert.That(ribbon.SelectedItem, Is.SameAs(workbookPage));
            Assert.That(FileMenuCaptions(window), Does.Contain("Workbook _protection…"));
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var tabs = Find<TabStrip>(preview, "WorksheetTabs");
            var add = Find<Button>(preview, "WorksheetAddButton");
            Assert.That(add.IsEffectivelyEnabled, Is.True);
            AssertTabActions(window, tabs, enabled: true);

            ConfirmStructureProtection(window, "Cancel");
            Assert.That(document.Workbook.GetWorkbookProtection().StructureLocked, Is.False);
            ConfirmStructureProtection(window, "Protect structure");
            Assert.That(document.Workbook.GetWorkbookProtection().StructureLocked, Is.True);
            Assert.That(Find<TextBlock>(window, "WorkbookStatus").Text, Does.Contain("Workbook structure protected"));
            Assert.That(add.IsEffectivelyEnabled, Is.False);
            AssertTabActions(window, tabs, enabled: false);

            Click(window, TabAt(tabs, 1));
            Assert.That(preview.SelectedWorksheet, Is.EqualTo("Details"));
            Assert.That(document.Workbook.IsProtectedSheet("Details"), Is.False);
            var input = Find<TextBox>(window, "CellInput");
            Assert.That(input.IsEnabled, Is.True);
            Assert.That(input.Focus(), Is.True);
            window.KeyTextInput("Still editable");
            window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            window.KeyRelease(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
            Dispatcher.UIThread.RunJobs();
            Assert.That(document.GetCellInput("Details", "A1"), Is.EqualTo("Still editable"));

            Click(window, Find<TabItem>(ribbon, "WorksheetCommandsPage"));
            Assert.That(Find<Button>(ribbon, "AddWorksheetTool").IsEnabled, Is.False);
            Assert.That(Find<Button>(ribbon, "WorksheetProtectionTool").IsEnabled, Is.True);

            Click(window, workbookPage);
            ConfirmStructureProtection(window, "Remove protection");
            Assert.That(document.Workbook.GetWorkbookProtection().StructureLocked, Is.False);
            Assert.That(Find<TextBlock>(window, "WorkbookStatus").Text, Does.Not.Contain("Workbook structure protected"));
            Assert.That(add.IsEffectivelyEnabled, Is.True);
            AssertTabActions(window, tabs, enabled: true);
            Assert.That(tabs.Items, Is.EqualTo(new[] { "Sheet1", "Details" }));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies hosts can omit workbook structure protection while still exposing worksheet protection.</summary>
    [AvaloniaTest]
    public void HidingTheWorkbookProtectionCommandLeavesWorksheetProtectionAvailable()
    {
        var document = DemoWorkbook.Create();
        var options = new WorkbookCommandOptions
        {
            AllowedCommands = WorkbookCommand.All & ~WorkbookCommand.ProtectWorkbook,
        };
        var window = ShowWorkbook(document, options);
        try
        {
            var ribbon = Find<TabControl>(window, "WorkbookCommandRibbon");
            Assert.That(ribbon.GetVisualDescendants().OfType<Button>().Select(button => button.Name),
                Does.Not.Contain("WorkbookProtectionTool"));
            Assert.That(FileMenuCaptions(window), Does.Not.Contain("Workbook _protection…"));

            Click(window, Find<TabItem>(ribbon, "WorksheetCommandsPage"));
            Click(window, Find<Button>(ribbon, "WorksheetProtectionTool"));
            var protection = window.OwnedWindows.Single(child => child.Title == "Worksheet protection · Sheet1");
            Click(protection, Find<CheckBox>(protection, "ProtectWorksheet"));
            Click(protection, ButtonWithCaption(protection, "OK"));
            Assert.That(document.Workbook.IsProtectedSheet("Sheet1"), Is.True);
            Assert.That(document.Workbook.GetWorkbookProtection().StructureLocked, Is.False);
            Assert.That(Find<TextBlock>(window, "WorkbookStatus").Text, Is.EqualTo("Sheet protected"));
            Assert.That(Find<Button>(ribbon, "AddWorksheetTool").IsEnabled, Is.True);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    private static WorkbookWindow ShowWorkbook(DemoWorkbook document, WorkbookCommandOptions? options = null)
    {
        var window = new WorkbookWindow(new WorkbookWindows(options), document);
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    private static void ConfirmStructureProtection(WorkbookWindow window, string caption)
    {
        Click(window, Find<Button>(window, "WorkbookProtectionTool"));
        var dialog = window.OwnedWindows.Single(child => child.Title == "Workbook protection");
        Click(dialog, ButtonWithCaption(dialog, caption));
    }

    private static void AssertTabActions(WorkbookWindow window, TabStrip tabs, bool enabled)
    {
        var tab = TabAt(tabs, 1);
        Click(window, tab, MouseButton.Right);
        var menu = tab.ContextMenu ?? throw new AssertionException("The worksheet context menu is missing.");
        Assert.That(menu.IsOpen, Is.True);
        var items = menu.Items.OfType<MenuItem>().ToArray();
        var actions = items
            .Where(item => item.Header is "Rename worksheet" or "Delete worksheet").ToArray();
        Assert.That(actions.Select(item => item.Header), Is.EqualTo(new[] { "Rename worksheet", "Delete worksheet" }));
        Assert.That(actions.Select(item => item.IsEffectivelyEnabled), Is.EqualTo(new[] { enabled, enabled }));
        Assert.That(items.Single(item => item.Name == "WorksheetTabColorMenuItem").IsEffectivelyEnabled, Is.EqualTo(enabled));
        menu.Close();
        Dispatcher.UIThread.RunJobs();
    }

    private static Button ButtonWithCaption(Window parent, string caption) =>
        parent.GetVisualDescendants().OfType<Button>().Single(button => Equals(button.Content, caption));

    private static IEnumerable<object?> FileMenuCaptions(WorkbookWindow window) =>
        Find<Menu>(window, "WorkbookMenu").Items.OfType<MenuItem>().Single(item => Equals(item.Header, "_File"))
            .Items.OfType<MenuItem>().Select(item => item.Header);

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
