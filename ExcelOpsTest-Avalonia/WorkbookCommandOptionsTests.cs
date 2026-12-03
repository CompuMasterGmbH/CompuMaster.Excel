using System.Windows.Input;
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

/// <summary>Exercises the host's command allowlist across the workbook interface.</summary>
[SetUICulture("en-US")]
public sealed class WorkbookCommandOptionsTests
{
    /// <summary>Verifies global restrictions also apply to input, shortcuts and both worksheet context surfaces.</summary>
    [AvaloniaTest]
    public void GlobalRestrictionsCannotBeBypassedThroughTheGridOrWorksheetTabs()
    {
        var options = new WorkbookCommandOptions
        {
            AllowedCommands = WorkbookCommand.All &
                ~(WorkbookCommand.EditCell | WorkbookCommand.ClearCell | WorkbookCommand.DeleteWorksheet),
        };
        var document = DemoWorkbook.Create();
        document.SetCellInput("Sheet1", "A1", "Preserve me");
        document.AddWorksheet("Details");
        var window = Show(new WorkbookWindow(new WorkbookWindows(options), document));
        try
        {
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var grid = Find<Control>(preview, "WorksheetGrid");
            var input = Find<TextBox>(window, "CellInput");
            var ribbon = Find<TabControl>(window, "WorkbookCommandRibbon");
            var editMenu = MenuItems(Find<Menu>(window, "WorkbookMenu")).Single(item => Equals(item.Header, "_Edit"));
            Assert.That(MenuHeaders(editMenu), Does.Not.Contain(DemoText.Get("ClearCell")));

            var cells = ribbon.Items.OfType<TabItem>().Single(page => page.Name == "CellCommandsPage");
            Click(window, cells);
            Assert.That(Find<Button>(ribbon, "CopyCellTool").IsEffectivelyVisible, Is.True);
            Assert.That(HasVisual(ribbon, "ClearCellTool"), Is.False);

            Assert.That(input.IsEnabled, Is.False);
            Assert.That(grid.Focus(), Is.True);
            Press(window, Key.F2, PhysicalKey.F2);
            Assert.That(input.IsFocused, Is.False);
            Press(window, Key.Delete, PhysicalKey.Delete);
            Assert.That(document.GetCellInput("Sheet1", "A1"), Is.EqualTo("Preserve me"));

            Click(window, grid, MouseButton.Right, new Point(75, 35));
            var cellMenu = preview.ContextMenu ?? throw new AssertionException("The cell context menu did not open.");
            Assert.That(cellMenu.IsOpen, Is.True);
            Assert.That(MenuHeaders(cellMenu), Does.Contain(DemoText.Get("CopyCell")));
            Assert.That(MenuHeaders(cellMenu), Does.Not.Contain(DemoText.Get("ClearCell")));
            cellMenu.Close();
            Dispatcher.UIThread.RunJobs();

            var tabs = Find<TabStrip>(preview, "WorksheetTabs");
            var detailsTab = TabAt(tabs, 1);
            Click(window, detailsTab, MouseButton.Right);
            var sheetMenu = detailsTab.ContextMenu ?? throw new AssertionException("The worksheet context menu did not open.");
            Assert.That(sheetMenu.IsOpen, Is.True);
            Assert.That(MenuHeaders(sheetMenu), Does.Contain("Rename worksheet").And.Not.Contain("Delete worksheet"));
            Assert.That(tabs.Items, Is.EqualTo(new[] { "Sheet1", "Details" }));
            sheetMenu.Close();
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies an action can stay usable through the menu while omitted from other surfaces.</summary>
    [AvaloniaTest]
    public void SurfaceMasksOmitEmptyGroupsAndKeepAnIndependentlyAllowedMenuAction()
    {
        var options = new WorkbookCommandOptions
        {
            MenuCommands = WorkbookCommand.ClearCell,
            RibbonCommands = WorkbookCommand.Recalculate,
            ContextMenuCommands = WorkbookCommand.None,
            ShortcutCommands = WorkbookCommand.None,
        };
        var document = DemoWorkbook.Create();
        document.SetCellInput("Sheet1", "A1", "Pending");
        var window = Show(new WorkbookWindow(new WorkbookWindows(options), document));
        try
        {
            var menu = Find<Menu>(window, "WorkbookMenu");
            Assert.That(MenuHeaders(menu), Is.EqualTo(new[] { "_Edit" }));
            var editMenu = MenuItems(menu).Single();
            Assert.That(editMenu.Items, Has.Count.EqualTo(1));
            Assert.That(MenuHeaders(editMenu), Is.EqualTo(new[] { DemoText.Get("ClearCell") }));
            var ribbon = Find<TabControl>(window, "WorkbookCommandRibbon");
            Assert.That(ribbon.Items.OfType<TabItem>().Select(page => page.Name),
                Is.EqualTo(new[] { "WorkbookCommandsPage" }));
            Assert.That(Find<Button>(ribbon, "RecalculateWorkbookTool").IsEffectivelyVisible, Is.True);

            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var grid = Find<Control>(preview, "WorksheetGrid");
            var input = Find<TextBox>(window, "CellInput");
            Assert.That(input.IsEnabled, Is.True);
            Assert.That(grid.Focus(), Is.True);
            Press(window, Key.F2, PhysicalKey.F2);
            Assert.That(input.IsFocused, Is.False);
            Press(window, Key.Delete, PhysicalKey.Delete);
            Assert.That(document.GetCellInput("Sheet1", "A1"), Is.EqualTo("Pending"));
            Click(window, grid, MouseButton.Right, new Point(75, 35));
            Assert.That(preview.ContextMenu, Is.Null);

            Click(window, editMenu);
            Click(window, MenuItems(editMenu).Single());
            Assert.That(document.GetCellInput("Sheet1", "A1"), Is.Empty);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies closing a modified workbook respects the global save restrictions.</summary>
    [AvaloniaTest]
    public void ClosingWithBothSaveCommandsDisabledOffersDiscardOrCancel()
    {
        var options = new WorkbookCommandOptions
        {
            AllowedCommands = WorkbookCommand.All & ~(WorkbookCommand.SaveWorkbook | WorkbookCommand.SaveWorkbookAs),
        };
        var document = DemoWorkbook.Create();
        document.SetCellInput("Sheet1", "A1", "Unsaved");
        var window = Show(new WorkbookWindow(new WorkbookWindows(options), document));
        try
        {
            window.Close();
            Dispatcher.UIThread.RunJobs();
            var prompt = window.OwnedWindows.Single(child => child.Title == "Unsaved changes");
            var buttons = prompt.GetVisualDescendants().OfType<Button>().ToArray();
            Assert.That(buttons.Select(button => button.Content), Is.EquivalentTo(new[] { "Discard", "Cancel" }));
            Click(prompt, buttons.Single(button => Equals(button.Content, "Cancel")));
            Assert.That(window.IsVisible, Is.True);
            Assert.That(document.GetCellInput("Sheet1", "A1"), Is.EqualTo("Unsaved"));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies the independently configured compact toolbar shows only its allowed commands.</summary>
    [AvaloniaTest]
    public void CompactToolbarUsesItsOwnSurfaceMask()
    {
        var options = new WorkbookCommandOptions
        {
            RibbonCommands = WorkbookCommand.SaveWorkbook,
            ToolbarCommands = WorkbookCommand.Recalculate,
        };
        var window = Show(new WorkbookWindow(new WorkbookWindows(options, useCompactToolbar: true), DemoWorkbook.Create()));
        try
        {
            var toolbar = Find<Control>(window, "QuickActions");
            Assert.That(Find<Button>(toolbar, "RecalculateWorkbookTool").IsEffectivelyVisible, Is.True);
            Assert.That(HasVisual(toolbar, "SaveWorkbookTool"), Is.False);
            Assert.That(HasVisual(window, "WorkbookCommandRibbon"), Is.False);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies a keyboard-only workbook action remains available without the menu, ribbon or toolbar.</summary>
    [AvaloniaTest]
    public void WorkbookShortcutCanRunWithoutAVisibleCommandSurface()
    {
        var options = new WorkbookCommandOptions
        {
            MenuCommands = WorkbookCommand.None,
            RibbonCommands = WorkbookCommand.None,
            ToolbarCommands = WorkbookCommand.None,
            ShortcutCommands = WorkbookCommand.NewWorkbook,
        };
        var windows = new WorkbookWindows(options);
        var window = Show(new WorkbookWindow(windows, DemoWorkbook.Create()));
        try
        {
            Assert.That(HasVisual(window, "WorkbookMenu"), Is.False);
            Assert.That(HasVisual(window, "QuickActions"), Is.False);
            Assert.That(Find<Control>(window, "WorksheetGrid").Focus(), Is.True);

            var modifier = OperatingSystem.IsMacOS() ? RawInputModifiers.Meta : RawInputModifiers.Control;
            Press(window, Key.N, PhysicalKey.N, modifier);
            Assert.That(windows.Windows, Has.Count.EqualTo(2));
            Assert.That(windows.Windows[0], Is.SameAs(window));
        }
        finally
        {
            foreach (var openWindow in windows.Windows.ToArray())
                CloseWithoutSaving(openWindow);
        }
    }

    /// <summary>Verifies replacing the options rebinds existing worksheet tab actions without changing the sheet list.</summary>
    [AvaloniaTest]
    public void ReplacingPreviewOptionsRevokesAndRestoresExistingHostCommands()
    {
        using var document = DemoWorkbook.Create();
        document.AddWorksheet("Details");
        var calls = new List<(string Action, object? Parameter)>();
        var preview = new WorksheetPreviewControl
        {
            Workbook = document.Workbook,
            AddWorksheetCommand = new CallbackCommand(parameter => calls.Add(("add", parameter))),
            RenameWorksheetCommand = new CallbackCommand(parameter => calls.Add(("rename", parameter))),
            DeleteWorksheetCommand = new CallbackCommand(parameter => calls.Add(("delete", parameter))),
        };
        var window = Show(new Window { Width = 480, Height = 250, Content = preview });
        try
        {
            var tabs = Find<TabStrip>(preview, "WorksheetTabs");
            var add = Find<Button>(preview, "WorksheetAddButton");
            Assert.That(add.IsEffectivelyVisible, Is.True);
            Assert.That(MenuHeaders(TabAt(tabs, 1).ContextMenu!), Is.EqualTo(new[] { "Rename worksheet", "Delete worksheet" }));
            Click(window, add);

            preview.CommandOptions = new WorkbookCommandOptions
            {
                WorksheetTabCommands = WorkbookCommand.None,
                ContextMenuCommands = WorkbookCommand.RenameWorksheet,
            };
            Dispatcher.UIThread.RunJobs();
            Assert.That(add.IsEffectivelyVisible, Is.False);
            var detailsTab = TabAt(tabs, 1);
            Click(window, detailsTab, MouseButton.Right);
            var menu = detailsTab.ContextMenu ?? throw new AssertionException("The worksheet context menu did not open.");
            Assert.That(menu.IsOpen, Is.True);
            Assert.That(MenuHeaders(menu), Is.EqualTo(new[] { "Rename worksheet" }));
            Click(window, MenuItems(menu).Single());

            preview.CommandOptions = new WorkbookCommandOptions
            {
                AllowedCommands = WorkbookCommand.All & ~WorkbookCommand.RenameWorksheet,
                ContextMenuCommands = WorkbookCommand.RenameWorksheet,
            };
            Dispatcher.UIThread.RunJobs();
            Assert.That(TabAt(tabs, 1).ContextMenu, Is.Null);

            preview.CommandOptions = new WorkbookCommandOptions();
            Dispatcher.UIThread.RunJobs();
            Assert.That(add.IsEffectivelyVisible, Is.True);
            Assert.That(MenuHeaders(TabAt(tabs, 1).ContextMenu!), Is.EqualTo(new[] { "Rename worksheet", "Delete worksheet" }));
            Assert.That(calls, Is.EqualTo(new (string, object?)[] { ("add", null), ("rename", "Details") }));
            Assert.That(tabs.Items, Is.EqualTo(new[] { "Sheet1", "Details" }));
        }
        finally
        {
            window.Close();
        }
    }

    private static T Show<T>(T window) where T : Window
    {
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    private static T Find<T>(Control parent, string name) where T : Control =>
        parent.GetVisualDescendants().OfType<T>().Single(child => child.Name == name);

    private static bool HasVisual(Control parent, string name) =>
        parent.GetVisualDescendants().OfType<Control>().Any(child => child.Name == name);

    private static TabStripItem TabAt(TabStrip tabs, int index) =>
        tabs.ContainerFromIndex(index) as TabStripItem ?? throw new AssertionException("The worksheet tab is missing.");

    private static IEnumerable<MenuItem> MenuItems(ItemsControl control) => control.Items.OfType<MenuItem>();

    private static IEnumerable<object?> MenuHeaders(ItemsControl control) => MenuItems(control).Select(item => item.Header);

    private static void Click(Window window, Control control, MouseButton button = MouseButton.Left, Point? position = null)
    {
        var center = position ?? new Point(control.Bounds.Width / 2, control.Bounds.Height / 2);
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

    private static void CloseWithoutSaving(WorkbookWindow window)
    {
        window.Close();
        Dispatcher.UIThread.RunJobs();
        foreach (var dialog in window.OwnedWindows.ToArray())
            dialog.Close(DocumentChoice.Discard);
        Dispatcher.UIThread.RunJobs();
    }

    private sealed class CallbackCommand(Action<object?> callback) : ICommand
    {
        public event EventHandler? CanExecuteChanged { add { } remove { } }
        public bool CanExecute(object? parameter) => true;
        public void Execute(object? parameter) => callback(parameter);
    }
}
