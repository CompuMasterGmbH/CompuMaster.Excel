using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Data;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using static SpreadsheetPreviewSample.DemoText;

namespace SpreadsheetPreviewSample;

internal sealed partial class WorkbookWindow
{
    private readonly Button _copyCellTool = RibbonButton("CopyCellTool", "RibbonCopy", "CopyCell", WorkbookCommandIcon.Copy);
    private readonly Button _pasteCellTool = RibbonButton("PasteCellTool", "RibbonPaste", "PasteCell", WorkbookCommandIcon.Paste);
    private readonly Button _formatCellTool = RibbonButton("FormatCellTool", "RibbonCellFormat", "FormatCellsMenu", WorkbookCommandIcon.Format);
    private readonly Button _addWorksheetTool = RibbonButton("AddWorksheetTool", "RibbonAddWorksheet", "AddWorksheet", WorkbookCommandIcon.AddWorksheet);
    private readonly ToggleButton _showWorksheetTabsTool = ConfigureRibbonButton(
        new ToggleButton(), "ShowWorksheetTabsTool", "RibbonWorksheetTabs", "ShowWorksheetTabs", WorkbookCommandIcon.WorksheetTabs);

    private bool CanChangeWorksheetStructure => !_busy && _document is { WorkbookStructureLocked: false };

    private bool CanAddWorksheet => CanChangeWorksheetStructure && _commandOptions.IsAllowed(WorkbookCommand.AddWorksheet);

    private Control? BuildWorkbookTools(MenuItem newWorkbook, MenuItem openWorkbook, MenuItem save, MenuItem saveAs,
        MenuItem recalculate, MenuItem workbookProtection)
    {
        _copyCellTool.Click += async (_, _) => await RunOnSelectedCellAsync(CopyCellAsync);
        _pasteCellTool.Click += async (_, _) => await RunOnSelectedCellAsync(PasteCellAsync);
        _formatCellTool.Click += async (_, _) => await RunAsync(FormatActiveSelectionAsync);
        _addWorksheetTool.Click += async (_, _) => await RunAsync(AddSheetAsync);
        _showWorksheetTabsTool.Bind(ToggleButton.IsCheckedProperty, new Binding(nameof(WorksheetPreviewControl.ShowWorksheetTabs))
        {
            Source = _preview,
            Mode = BindingMode.OneWay,
        });
        _showWorksheetTabsTool.Click += (_, _) => ToggleWorksheetTabs();

        var surface = _windows.UseCompactToolbar ? WorkbookCommandSurface.Toolbar : WorkbookCommandSurface.Ribbon;
        var files = VisibleTools(
            (WorkbookCommand.NewWorkbook, MenuTool("NewWorkbookTool", "RibbonNew", "NewWorkbook", WorkbookCommandIcon.New, newWorkbook)),
            (WorkbookCommand.OpenWorkbook, MenuTool("OpenWorkbookTool", "RibbonOpen", "OpenWorkbook", WorkbookCommandIcon.Open, openWorkbook)),
            (WorkbookCommand.SaveWorkbook, MenuTool("SaveWorkbookTool", "RibbonSave", "SaveWorkbook", WorkbookCommandIcon.Save, save)),
            (WorkbookCommand.SaveWorkbookAs, MenuTool("SaveAsTool", "RibbonSaveAs", "SaveAs", WorkbookCommandIcon.SaveAs, saveAs)));
        var calculation = VisibleTools((WorkbookCommand.Recalculate,
            MenuTool("RecalculateWorkbookTool", "RibbonRecalculate", "Recalculate", WorkbookCommandIcon.Recalculate, recalculate)));
        var protection = VisibleTools((WorkbookCommand.ProtectWorkbook,
            MenuTool("WorkbookProtectionTool", "WorkbookProtection", "WorkbookProtectionMenu", WorkbookCommandIcon.ProtectWorkbook, workbookProtection)));
        var clipboard = VisibleTools((WorkbookCommand.CopyCell, _copyCellTool), (WorkbookCommand.PasteCell, _pasteCellTool));
        var editing = VisibleTools(
            (WorkbookCommand.ClearCell, MenuTool("ClearCellTool", "RibbonClear", "ClearCell", WorkbookCommandIcon.Clear, _clearCell)),
            (WorkbookCommand.FormatCell, _formatCellTool));
        var sheets = VisibleTools(
            (WorkbookCommand.AddWorksheet, _addWorksheetTool),
            (WorkbookCommand.ProtectWorksheet,
                MenuTool("WorksheetProtectionTool", "RibbonProtection", "WorksheetProtectionMenu", WorkbookCommandIcon.Protect, _worksheetProtection)));
        var display = VisibleTools((WorkbookCommand.ToggleWorksheetTabs, _showWorksheetTabsTool));

        if (_windows.UseCompactToolbar)
            return BuildCompactToolbar(files, calculation, protection, clipboard, editing, sheets, display);

        var ribbon = new TabControl
        {
            Name = "WorkbookCommandRibbon",
            Margin = new Thickness(8, 4, 8, 5),
            Padding = new Thickness(0),
        };
        AddRibbonPage(ribbon, "WorkbookCommandsPage", "RibbonWorkbook",
            ("RibbonFiles", files), ("RibbonCalculation", calculation), ("RibbonProtectWorkbook", protection));
        AddRibbonPage(ribbon, "CellCommandsPage", "RibbonCells", ("RibbonClipboard", clipboard), ("RibbonEdit", editing));
        AddRibbonPage(ribbon, "WorksheetCommandsPage", "RibbonWorksheet", ("RibbonManageSheet", sheets), ("RibbonDisplay", display));
        if (ribbon.Items.Count == 0) return null;
        ribbon.SelectedIndex = 0;
        AutomationProperties.SetName(ribbon, Get("RibbonAccessibleName"));
        return new Border { Name = "QuickActions", Child = ribbon };

        Button[] VisibleTools(params (WorkbookCommand Id, Button Button)[] tools) =>
            tools.Where(tool => _commandOptions.IsVisible(tool.Id, surface)).Select(tool => tool.Button).ToArray();
    }

    private static Control? BuildCompactToolbar(params Button[][] groups)
    {
        var actions = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(8, 3), Spacing = 3 };
        foreach (var group in groups.Where(group => group.Length > 0))
        {
            if (actions.Children.Count > 0)
                actions.Children.Add(new Border
                {
                    Width = 1,
                    Margin = new Thickness(4, 4),
                    Background = new SolidColorBrush(Color.FromArgb(86, 108, 126, 150)),
                });
            foreach (var button in group) actions.Children.Add(button);
        }
        if (actions.Children.Count == 0) return null;
        var scroll = ScrollHorizontally(actions);
        scroll.Name = "WorkbookToolbar";
        AutomationProperties.SetName(scroll, Get("RibbonAccessibleName"));
        return new Border { Name = "QuickActions", Child = scroll };
    }

    private void UpdateRibbonCommands(bool canEdit)
    {
        var cell = _busy ? null : SelectedCell;
        var hasCell = _document is not null && cell is not null;
        _copyCellTool.IsEnabled = hasCell;
        _pasteCellTool.IsEnabled = hasCell && canEdit;
        _formatCellTool.IsEnabled = !_busy && _document is { } document && _preview.SelectedWorksheet is { } sheet &&
            (_preview.SelectionKind == WorksheetSelectionKind.Cell && document.AllowsFormatting(sheet, ExcelWorksheetAllowedActions.FormatCells) ||
             IsCellRangeSelected && document.CanFormatSelection(sheet, _preview.SelectedRanges));
        _addWorksheetTool.IsEnabled = CanAddWorksheet;
        _showWorksheetTabsTool.IsEnabled = !_busy && _document is not null;
    }

    private void ToggleWorksheetTabs()
    {
        if (_commandOptions.IsAllowed(WorkbookCommand.ToggleWorksheetTabs))
            _preview.ShowWorksheetTabs = !_preview.ShowWorksheetTabs;
    }

    private Task RunOnSelectedCellAsync(Func<string, string, Task> action) =>
        SelectedCell is { } cell ? RunAsync(() => action(cell.Sheet, cell.Address)) : Task.CompletedTask;

    private static void AddRibbonPage(TabControl ribbon, string name, string label, params (string Label, Button[] Tools)[] groups)
    {
        var actions = new StackPanel
        {
            Margin = new Thickness(0, 4, 0, 0),
            Orientation = Orientation.Horizontal,
            Spacing = 6,
        };
        foreach (var group in groups.Where(group => group.Tools.Length > 0))
            actions.Children.Add(RibbonGroup(group.Label, group.Tools));
        if (actions.Children.Count == 0) return;
        ribbon.Items.Add(new TabItem
        {
            Name = name,
            Header = Get(label),
            FontSize = 13,
            Padding = new Thickness(12, 4),
            Content = ScrollHorizontally(actions),
        });
    }

    private static ScrollViewer ScrollHorizontally(Control content) => new()
    {
        HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
        VerticalScrollBarVisibility = ScrollBarVisibility.Disabled,
        Content = content,
    };

    private static Border RibbonGroup(string label, params Button[] buttons)
    {
        var actions = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 2 };
        foreach (var button in buttons) actions.Children.Add(button);
        var group = new Border
        {
            CornerRadius = new CornerRadius(7),
            Padding = new Thickness(5, 3),
            BorderThickness = new Thickness(1),
            BorderBrush = new SolidColorBrush(Color.FromArgb(86, 108, 126, 150)),
            Background = new SolidColorBrush(Color.FromArgb(22, 107, 133, 167)),
            Child = new StackPanel
            {
                Spacing = 2,
                Children =
                {
                    new TextBlock { Text = Get(label), FontSize = 11, Margin = new Thickness(5, 0, 5, 0) },
                    actions,
                },
            },
        };
        return group;
    }

    private static Button MenuTool(string name, string label, string description, WorkbookCommandIcon icon, MenuItem command)
    {
        var button = RibbonButton(name, label, description, icon);
        button.Bind(IsEnabledProperty, command.GetObservable(IsEnabledProperty));
        button.Click += (_, _) => command.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        return button;
    }

    private static Button RibbonButton(string name, string label, string description, WorkbookCommandIcon icon) =>
        ConfigureRibbonButton(new Button { Background = Brushes.Transparent }, name, label, description, icon);

    private static T ConfigureRibbonButton<T>(T button, string name, string label, string description, WorkbookCommandIcon icon)
        where T : Button
    {
        button.Name = name;
        button.Padding = new Thickness(7, 4);
        button.MinHeight = 28;
        button.Content = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            Spacing = 5,
            Children =
            {
                WorkbookCommandIcons.Create(icon),
                new TextBlock { Text = Get(label), FontSize = 12, VerticalAlignment = VerticalAlignment.Center },
            },
        };
        var commandName = Get(description).Replace("_", "", StringComparison.Ordinal).TrimEnd('…');
        AutomationProperties.SetName(button, commandName);
        ToolTip.SetTip(button, commandName);
        return button;
    }
}
