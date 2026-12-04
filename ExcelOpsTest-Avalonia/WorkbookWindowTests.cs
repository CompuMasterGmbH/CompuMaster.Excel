using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Headless.NUnit;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using NUnit.Framework;
using SpreadsheetPreviewSample;

namespace CompuMaster.Excel.TestAvalonia;

/// <summary>Exercises the public demo's workbook window on the Avalonia headless platform.</summary>
[SetUICulture("en-US")]
public sealed class WorkbookWindowTests
{
    /// <summary>Verifies file activation opens a workbook using the window's custom extension profile.</summary>
    [AvaloniaTest]
    public async Task FileActivationOpensAConfiguredCustomExtension()
    {
        var formats = new OpenXmlWorkbookFileFormats(
            new Dictionary<string, OpenXmlWorkbookFileKind> { [".acmereport"] = OpenXmlWorkbookFileKind.Workbook }, ".acmereport");
        var path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.acmereport");
        var windows = new WorkbookWindows(fileFormats: formats);
        using (var source = DemoWorkbook.Create(formats))
        {
            source.SetCellInput("Sheet1", "A1", "Opened from file activation");
            source.Save(path);
        }

        var window = new WorkbookWindow(windows, DemoWorkbook.Create(formats));
        window.Show();
        try
        {
            window.EnqueueActivatedFile(path);
            for (var attempt = 0; attempt < 100 && window.DocumentPath != path; attempt++)
                await Task.Delay(10);

            Assert.That(window.DocumentPath, Is.EqualTo(path));
            Assert.That(Find<TextBox>(window, "CellInput").Text, Is.EqualTo("Opened from file activation"));
        }
        finally
        {
            CloseAllWithoutSaving(windows);
            File.Delete(path);
        }
    }

    /// <summary>Verifies the format shortcut applies changes only to the cells across separate selected areas.</summary>
    [AvaloniaTest]
    public void FormattingDisjointSelectionPreservesTheGap()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var sheet = preview.SelectedWorksheet!;
            var workbook = preview.Workbook!;
            var grid = Find<Control>(preview, "WorksheetGrid");
            DragGrid(window, grid, new Point(79, 32), new Point(128, 57), RawInputModifiers.None);
            DragGrid(window, grid, new Point(260, 32), new Point(260, 57), RawInputModifiers.Control);
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.MultipleRanges));
            Assert.That(preview.SelectedRanges, Has.Count.EqualTo(2));
            Assert.That(Find<TextBlock>(window, "SelectionStatus").Text, Is.EqualTo("2 ranges selected"));

            var modifier = OperatingSystem.IsMacOS() ? RawInputModifiers.Meta : RawInputModifiers.Control;
            Press(window, Key.D1, PhysicalKey.Digit1, modifier);
            var dialog = window.OwnedWindows.Single(child => child.Title == "Format selected cells");
            EnterText(dialog, Find<TextBox>(dialog, "CellNumberFormat"), "0.00");
            Click(dialog, FindButton(dialog, "OK"));
            string FormatAt(string address) => workbook.GetCellFormatting(new ExcelCell(sheet, address, ExcelCell.ValueTypes.All)).NumberFormat;
            Assert.That(FormatAt("A1"), Is.EqualTo("0.00"));
            Assert.That(FormatAt("B2"), Is.EqualTo("0.00"));
            Assert.That(FormatAt("D2"), Is.EqualTo("0.00"));
            Assert.That(FormatAt("C1"), Is.Not.EqualTo("0.00"));
            Assert.That(preview.SelectedRanges, Has.Count.EqualTo(2));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies the demo uses its packaged icon and enables supported conditional formatting.</summary>
    [AvaloniaTest]
    public void DemoUsesItsIconAndEnablesConditionalFormatting()
    {
        var window = ShowWorkbookWindow();
        try
        {
            Assert.That(window.Icon, Is.Not.Null);
            Assert.That(Find<WorksheetPreviewControl>(window, "WorkbookGrid").ShowConditionalFormatting, Is.True);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies the commands and workbook status occupy distinct rows and reflect an edit.</summary>
    [AvaloniaTest]
    public void ToolbarAndStatusHaveTheirOwnRows()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var menu = Find<Menu>(window, "WorkbookMenu");
            var toolbar = Find<Control>(window, "QuickActions");
            var address = Find<TextBox>(window, "CellAddress");
            var grid = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var status = Find<TextBlock>(window, "WorkbookStatus");
            Assert.That(toolbar.TranslatePoint(default, window)!.Value.Y,
                Is.GreaterThanOrEqualTo(menu.TranslatePoint(new Point(0, menu.Bounds.Height), window)!.Value.Y));
            Assert.That(address.TranslatePoint(default, window)!.Value.Y,
                Is.GreaterThan(toolbar.TranslatePoint(default, window)!.Value.Y));
            Assert.That(status.TranslatePoint(default, window)!.Value.Y,
                Is.GreaterThanOrEqualTo(grid.TranslatePoint(new Point(0, grid.Bounds.Height), window)!.Value.Y));
            Assert.That(status.Text, Is.EqualTo("Ready"));

            var input = Find<TextBox>(window, "CellInput");
            EnterText(window, input, "Draft");
            Assert.That(status.Text, Is.EqualTo("Editing"));
            Press(window, Key.Escape, PhysicalKey.Escape);
            Assert.That(status.Text, Is.EqualTo("Ready"));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Exercises the column header context actions against the real XLSX model.</summary>
    [AvaloniaTest]
    public void ColumnContextCanHideAndRestoreAColumn()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var workbook = preview.Workbook!;
            var grid = Find<Control>(preview, "WorksheetGrid");
            RightClick(window, grid, new Point(74, 12));
            Assert.That(preview.SelectionKind, Is.EqualTo(WorksheetSelectionKind.Column));
            Assert.That(Find<TextBlock>(window, "SelectionStatus").Text, Is.EqualTo("Column A selected"));
            Assert.That(Find<TextBox>(window, "CellInput").IsEnabled, Is.False);
            ClickContextAction(window, preview, "_Hide column");
            Assert.That(workbook.GetColumnOutline("Sheet1", 0).Hidden, Is.True);

            RightClick(window, grid, new Point(74, 12));
            Assert.That(Find<TextBlock>(window, "SelectionStatus").Text, Is.EqualTo("Column B selected"));
            ClickContextAction(window, preview, "_Unhide column…");
            var dialog = window.OwnedWindows.Single(child => child.Title == "Unhide column");
            Assert.That(dialog.GetVisualDescendants().OfType<TextBox>().Single().Text, Is.EqualTo("A"));
            Click(dialog, FindButton(dialog, "OK"));
            Assert.That(workbook.GetColumnOutline("Sheet1", 0).Hidden, Is.False);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies changing a cell's format and lock from the dialog before protecting its sheet.</summary>
    [AvaloniaTest]
    public void FormatDialogUnlocksAnInputCellForProtectedEditing()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var preview = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var workbook = preview.Workbook!;
            var a1 = new ExcelCell("Sheet1", "A1", ExcelCell.ValueTypes.All);
            var grid = Find<Control>(preview, "WorksheetGrid");
            RightClick(window, grid, new Point(75, 35));
            ClickContextAction(window, preview, "_Format cells…");
            var format = window.OwnedWindows.Single(child => child.Title == "Format cells · A1");
            EnterText(format, Find<TextBox>(format, "CellNumberFormat"), "0.00");
            Click(format, Find<CheckBox>(format, "FormatBold"));
            Click(format, Find<CheckBox>(format, "FormatLocked"));
            Click(format, FindButton(format, "OK"));
            Assert.That(workbook.GetCellFormatting(a1).NumberFormat, Is.EqualTo("0.00"));
            Assert.That(workbook.GetCellFormatting(a1).Bold, Is.True);
            Assert.That(workbook.LookupCellIsLocked(a1), Is.False);

            RightClick(window, grid, new Point(20, 12));
            ClickContextAction(window, preview, "Worksheet _protection…");
            var protection = window.OwnedWindows.Single(child => child.Title == "Worksheet protection · Sheet1");
            Click(protection, Find<CheckBox>(protection, "ProtectWorksheet"));
            Click(protection, FindButton(protection, "OK"));
            Assert.That(workbook.IsProtectedSheet("Sheet1"), Is.True);
            Assert.That(Find<TextBlock>(window, "WorkbookStatus").Text, Is.EqualTo("Sheet protected"));

            preview.SelectCell(0, 0);
            Dispatcher.UIThread.RunJobs();
            Assert.That(Find<TextBox>(window, "CellInput").IsEnabled, Is.True);
            preview.SelectCell(0, 1);
            Dispatcher.UIThread.RunJobs();
            Assert.That(Find<TextBox>(window, "CellInput").IsEnabled, Is.False);
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies the demo uses German menus and confirmation text while keeping the workbook name intact.</summary>
    [AvaloniaTest, SetUICulture("de-DE")]
    public void GermanUiCultureLocalizesMenusAndTheUnsavedDialog()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var menu = window.GetVisualDescendants().OfType<Menu>().Single();
            var captions = menu.Items.OfType<MenuItem>().Select(item => item.Header).ToArray();
            Assert.That(captions, Does.Contain("_Datei"));
            Assert.That(captions, Does.Contain("_Fenster"));
            Assert.That(window.Title, Does.StartWith("Unbenannt"));
            Assert.That(ToolTip.GetTip(Find<Button>(window, "NewWorkbookTool")), Is.EqualTo("Neue Arbeitsmappe"));
            var grid = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            Assert.That(grid.SelectedWorksheet, Is.EqualTo("Sheet1"));

            var input = Find<TextBox>(window, "CellInput");
            EnterText(window, input, "Entwurf");
            ChooseCloseAction(window, "Abbrechen", "Ungespeicherte Änderungen");
            Assert.That(window.IsVisible, Is.True);
            Assert.That(input.Text, Is.EqualTo("Entwurf"));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies a new window opens a blank workbook and commits an edit when the formula field loses focus.</summary>
    [AvaloniaTest]
    public void BlankWorkbookCommitsAnUnusedCellOnFocusLossAndEscCancels()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var grid = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var address = Find<TextBox>(window, "CellAddress");
            var input = Find<TextBox>(window, "CellInput");
            Assert.That(window.Title, Is.EqualTo("Untitled · CompuMaster XLSX"));
            var workbook = grid.Workbook ?? throw new AssertionException("The grid has no workbook.");
            Assert.That(workbook.GetWorksheetPreviewNames(), Is.EqualTo(new[] { "Sheet1" }));
            Assert.That(grid.ActiveCellAddress, Is.EqualTo("A1"));
            Assert.That(input.Text, Is.Empty);

            EnterText(window, address, "F42");
            Press(window, Key.Enter, PhysicalKey.Enter);
            Assert.That(grid.ActiveCellAddress, Is.EqualTo("F42"));
            Assert.That(input.Text, Is.Empty);
            var sheet = grid.SelectedWorksheet ?? throw new AssertionException("The grid has no active worksheet.");
            Assert.That(workbook.LookupCellValueAsObject(sheet, 41, 5, FormulaCalculationMode.UseCachedValueOnly), Is.Null);

            EnterText(window, input, "999");
            Press(window, Key.Escape, PhysicalKey.Escape);
            Assert.That(input.Text, Is.Empty);
            Assert.That(workbook.LookupCellValueAsObject(sheet, 41, 5, FormulaCalculationMode.UseCachedValueOnly), Is.Null);
            Assert.That(window.Title, Is.EqualTo("Untitled · CompuMaster XLSX"));

            EnterText(window, input, "145");
            Assert.That(window.Title, Is.EqualTo("Untitled * · CompuMaster XLSX"));
            Assert.That(address.Focus(), Is.True);
            Dispatcher.UIThread.RunJobs();

            Assert.That(workbook.LookupCellValueAsObject(sheet, 41, 5, FormulaCalculationMode.UseCachedValueOnly),
                Is.TypeOf<double>().And.EqualTo(145));
            Assert.That(input.Text, Is.EqualTo("145"));
            Assert.That(window.Title, Is.EqualTo("Untitled * · CompuMaster XLSX"));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies the bottom tab bar can be toggled and can create a worksheet in the demo.</summary>
    [AvaloniaTest]
    public void ViewMenuTogglesWorksheetTabsAndPlusCreatesASheet()
    {
        var window = ShowWorkbookWindow();
        try
        {
            var grid = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var tabs = Find<TabStrip>(window, "WorksheetTabs");
            var menu = window.GetVisualDescendants().OfType<Menu>().Single();
            Assert.That(menu.Items.OfType<MenuItem>().Select(item => item.Header), Does.Not.Contain("_Worksheet"));
            var view = menu.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "_View"));
            var toggle = view.Items.OfType<MenuItem>().Single(item =>
                (item.Header as string)?.Contains("worksheet tabs", StringComparison.OrdinalIgnoreCase) == true);
            Assert.That(tabs.IsEffectivelyVisible, Is.True);
            Click(window, view);
            Click(window, toggle);
            Assert.That(tabs.IsEffectivelyVisible, Is.False);
            Click(window, view);
            Click(window, toggle);
            Assert.That(tabs.IsEffectivelyVisible, Is.True);

            Click(window, Find<Button>(window, "WorksheetAddButton"));
            var dialog = window.OwnedWindows.Single(child => child.Title == "Add worksheet");
            var input = dialog.GetVisualDescendants().OfType<TextBox>().Single();
            EnterText(dialog, input, "Costs");
            Click(dialog, FindButton(dialog, "OK"));

            Assert.That(tabs.Items.Cast<string>(), Is.EqualTo(new[] { "Sheet1", "Costs" }));
            Assert.That(grid.SelectedWorksheet, Is.EqualTo("Costs"));
        }
        finally
        {
            CloseWithoutSaving(window);
        }
    }

    /// <summary>Verifies File New leaves the original open and a pending edit survives a canceled close.</summary>
    [AvaloniaTest]
    public void NewWorkbookAndCloseHonorTheUnsavedChangesDialog()
    {
        var windows = new WorkbookWindows();
        var window = ShowWorkbookWindow(windows);
        try
        {
            var grid = Find<WorksheetPreviewControl>(window, "WorkbookGrid");
            var original = grid.Workbook ?? throw new AssertionException("The original window has no workbook.");
            var originalInput = Find<TextBox>(window, "CellInput");
            EnterText(window, originalInput, "Keep in first window");
            Press(window, Key.Enter, PhysicalKey.Enter);
            var menu = window.GetVisualDescendants().OfType<Menu>().Single();
            var file = menu.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "_File"));
            var create = file.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "_New workbook"));
            Assert.That(create.IsEnabled, Is.True);
            create.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
            Dispatcher.UIThread.RunJobs();
            Assert.That(windows.Windows, Has.Count.EqualTo(2));
            var second = windows.Windows.Single(candidate => !ReferenceEquals(candidate, window));
            var secondGrid = Find<WorksheetPreviewControl>(second, "WorkbookGrid");
            Assert.That(secondGrid.Workbook, Is.Not.SameAs(original));
            Assert.That(secondGrid.SelectedWorksheet, Is.EqualTo("Sheet1"));
            Assert.That(secondGrid.ActiveCellAddress, Is.EqualTo("A1"));
            Assert.That(grid.Workbook, Is.SameAs(original));
            Assert.That(original.LookupCellValueAsObject("Sheet1", 0, 0, FormulaCalculationMode.UseCachedValueOnly),
                Is.EqualTo("Keep in first window"));

            var input = Find<TextBox>(second, "CellInput");
            EnterText(second, input, "Pending text");
            Assert.That(second.Title, Is.EqualTo("Untitled * · CompuMaster XLSX"));
            var document = secondGrid.Workbook;

            ChooseCloseAction(second, "Cancel");
            Assert.That(second.IsVisible, Is.True);
            Assert.That(secondGrid.Workbook, Is.SameAs(document));
            Assert.That(input.Text, Is.EqualTo("Pending text"));

            ChooseCloseAction(second, "Discard");
            Assert.That(second.IsVisible, Is.False);
            Assert.That(secondGrid.Workbook, Is.Null);
            Assert.That(windows.Windows, Is.EqualTo(new[] { window }));
            Assert.That(Find<TextBox>(window, "CellInput").Text, Is.EqualTo("Keep in first window"));
        }
        finally
        {
            CloseAllWithoutSaving(windows);
        }
    }

    /// <summary>Verifies workbook windows can be selected by title and cycled in both directions.</summary>
    [AvaloniaTest]
    public void WindowMenuListsWorkbooksAndShortcutsCycleBothDirections()
    {
        var windows = new WorkbookWindows();
        var first = ShowWorkbookWindow(windows);
        try
        {
            var firstInput = Find<TextBox>(first, "CellInput");
            EnterText(first, firstInput, "Retain first workbook");
            Press(first, Key.Enter, PhysicalKey.Enter);
            var newWorkbook = Find<Button>(first, "NewWorkbookTool");
            Assert.That(ToolTip.GetTip(newWorkbook), Is.EqualTo("New workbook"));
            Click(first, newWorkbook);
            Assert.That(windows.Windows, Has.Count.EqualTo(2));
            var second = windows.Windows.Single(candidate => !ReferenceEquals(candidate, first));
            var third = ShowWorkbookWindow(windows);
            windows.Activate(second);
            Dispatcher.UIThread.RunJobs();
            Assert.That(windows.ActiveWindow, Is.SameAs(second));

            var secondGrid = Find<Control>(second, "WorksheetGrid");
            Assert.That(secondGrid.Focus(), Is.True);
            Press(second, Key.Tab, PhysicalKey.Tab, RawInputModifiers.Control);
            Assert.That(windows.ActiveWindow, Is.SameAs(third));

            var thirdGrid = Find<Control>(third, "WorksheetGrid");
            Assert.That(thirdGrid.Focus(), Is.True);
            Press(third, Key.Tab, PhysicalKey.Tab, RawInputModifiers.Control | RawInputModifiers.Shift);
            Assert.That(windows.ActiveWindow, Is.SameAs(second));

            var menu = second.GetVisualDescendants().OfType<Menu>().Single();
            var windowMenu = menu.Items.OfType<MenuItem>().Single(item => Equals(item.Header, "_Window"));
            Click(second, windowMenu);
            var openWindows = windowMenu.Items.OfType<MenuItem>().Where(item =>
                item.Header is string header && (header.EndsWith("Untitled", StringComparison.Ordinal) ||
                    header.EndsWith("Untitled *", StringComparison.Ordinal))).ToArray();
            Assert.That(openWindows, Has.Length.EqualTo(3));
            var dirtyWindow = openWindows.Single(item => item.Header is string header && header.Contains('*'));
            Click(second, dirtyWindow);
            Assert.That(windows.ActiveWindow, Is.SameAs(first));
            Assert.That(firstInput.Text, Is.EqualTo("Retain first workbook"));
        }
        finally
        {
            CloseAllWithoutSaving(windows);
        }
    }

    private static WorkbookWindow ShowWorkbookWindow(WorkbookWindows? windows = null)
    {
        var window = windows is null ? new WorkbookWindow() : new WorkbookWindow(windows, DemoWorkbook.Create());
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    private static T Find<T>(Control parent, string name) where T : Control =>
        parent.GetVisualDescendants().OfType<T>().Single(child => child.Name == name);

    private static Button FindButton(Window window, string caption) =>
        window.GetVisualDescendants().OfType<Button>().Single(button => Equals(button.Content, caption));

    private static void EnterText(Window window, TextBox textBox, string text)
    {
        Assert.That(textBox.IsFocused || textBox.Focus(), Is.True);
        textBox.SelectAll();
        window.KeyTextInput(text);
        Dispatcher.UIThread.RunJobs();
    }

    private static void Press(Window window, Key key, PhysicalKey physicalKey,
        RawInputModifiers modifiers = RawInputModifiers.None)
    {
        window.KeyPress(key, modifiers, physicalKey, null);
        window.KeyRelease(key, modifiers, physicalKey, null);
        Dispatcher.UIThread.RunJobs();
    }

    private static void Click(Window window, Control control)
    {
        var point = control.TranslatePoint(new Point(control.Bounds.Width / 2, control.Bounds.Height / 2), window)
            ?? throw new AssertionException("The action is not attached to its window.");
        window.MouseDown(point, MouseButton.Left);
        window.MouseUp(point, MouseButton.Left);
        Dispatcher.UIThread.RunJobs();
    }

    private static void RightClick(Window window, Control grid, Point position)
    {
        var point = grid.TranslatePoint(position, window)
            ?? throw new AssertionException("The grid is not attached to its window.");
        window.MouseDown(point, MouseButton.Right);
        window.MouseUp(point, MouseButton.Right);
        Dispatcher.UIThread.RunJobs();
    }

    private static void DragGrid(Window window, Control grid, Point start, Point end, RawInputModifiers modifiers)
    {
        var from = grid.TranslatePoint(start, window) ?? throw new AssertionException("Grid start is unattached.");
        var to = grid.TranslatePoint(end, window) ?? throw new AssertionException("Grid end is unattached.");
        window.MouseDown(from, MouseButton.Left, modifiers);
        window.MouseMove(to, modifiers | RawInputModifiers.LeftMouseButton);
        window.MouseUp(to, MouseButton.Left, modifiers);
        Dispatcher.UIThread.RunJobs();
    }

    private static void ClickContextAction(Window window, WorksheetPreviewControl preview, string caption)
    {
        Assert.That(preview.ContextMenu?.IsOpen, Is.True);
        var item = preview.ContextMenu!.Items.OfType<MenuItem>().Single(item => Equals(item.Header, caption));
        Click(window, item);
    }

    private static void ChooseCloseAction(WorkbookWindow window, string caption, string title = "Unsaved changes")
    {
        window.Close();
        Dispatcher.UIThread.RunJobs();
        var dialog = window.OwnedWindows.Single(child => child.Title == title);
        Assert.That(dialog.IsVisible, Is.True);
        Click(dialog, FindButton(dialog, caption));
    }

    private static void CloseWithoutSaving(WorkbookWindow window)
    {
        if (!window.IsVisible)
            return;
        window.Close();
        Dispatcher.UIThread.RunJobs();
        foreach (var dialog in window.OwnedWindows.ToArray())
            dialog.Close(DocumentChoice.Discard);
        Dispatcher.UIThread.RunJobs();
    }

    private static void CloseAllWithoutSaving(WorkbookWindows windows)
    {
        foreach (var window in windows.Windows.ToArray())
            CloseWithoutSaving(window);
    }
}
