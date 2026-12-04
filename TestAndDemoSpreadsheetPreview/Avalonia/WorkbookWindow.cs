using Avalonia;
using Avalonia.Automation;
using Avalonia.Automation.Peers;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using System.Windows.Input;
using static SpreadsheetPreviewSample.DemoText;

namespace SpreadsheetPreviewSample;

internal sealed partial class WorkbookWindow : Window
{
    private readonly WorksheetPreviewControl _preview = new()
    {
        Name = "WorkbookGrid",
        ShowFullGrid = true,
        ShowConditionalFormatting = true,
        ShowCellStatus = false,
    };
    private readonly TextBox _address = new() { Name = "CellAddress", MinWidth = 82, PlaceholderText = "A1" };
    private readonly TextBox _input = new() { Name = "CellInput", PlaceholderText = Get("CellInputPlaceholder") };
    private readonly TextBlock _message = new() { TextWrapping = TextWrapping.Wrap, IsVisible = false };
    private readonly TextBlock _status = new() { Name = "WorkbookStatus", FontSize = 12 };
    private readonly TextBlock _selectionStatus = new() { Name = "SelectionStatus", FontSize = 12 };
    private readonly WorkbookWindows _windows;
    private readonly WorkbookCommandOptions _commandOptions;
    private readonly Queue<string> _activatedFiles = [];
    private readonly MenuItem _windowMenu = new() { Header = Get("WindowMenu") };
    private readonly StackPanel _commandBar;
    private readonly MenuItem[] _documentActions;
    private readonly WorksheetCommand[] _worksheetCommands;
    private readonly MenuItem _clearCell;
    private readonly MenuItem _worksheetProtection;
    private DemoWorkbook? _document;
    private (string Sheet, string Address)? _editorCell;
    private string _initialInput = "";
    private bool _syncQueued;
    private bool _busy;
    private bool _closeApproved;
    private bool _closed;
    private bool _hasMultipleWorksheets;
    private bool _openingActivatedFiles;

    internal WorkbookWindow() : this(new WorkbookWindows(), DemoWorkbook.Create())
    {
    }

    internal WorkbookWindow(WorkbookWindows windows, DemoWorkbook document)
    {
        _windows = windows;
        _commandOptions = windows.CommandOptions;
        _preview.CommandOptions = _commandOptions;
        using (var iconStream = typeof(WorkbookWindow).Assembly.GetManifestResourceStream("SpreadsheetPreviewSample.CompuMasterXlsx.png")
            ?? throw new InvalidOperationException("The application icon resource is missing."))
            Icon = new WindowIcon(iconStream);
        Activated += (_, _) => _windows.RecordActivation(this);
        Width = 1040;
        Height = 680;
        MinWidth = 520;
        MinHeight = 340;

        var newWorkbook = Action(WorkbookCommand.NewWorkbook, Get("NewWorkbook"), NewAsync, key: Key.N);
        var openWorkbook = Action(WorkbookCommand.OpenWorkbook, Get("OpenWorkbook"), OpenAsync, key: Key.O);
        var save = Action(WorkbookCommand.SaveWorkbook, Get("SaveWorkbook"), () => SaveAsync(forcePicker: false), key: Key.S);
        var saveAs = Action(WorkbookCommand.SaveWorkbookAs, Get("SaveAs"), () => SaveAsync(forcePicker: true), key: Key.S, modifiers: KeyModifiers.Shift);
        var closeWorkbook = Action(WorkbookCommand.CloseWorkbook, Get("CloseWorkbook"), CloseWorkbookAsync, key: Key.W);
        var workbookProtection = Action(WorkbookCommand.ProtectWorkbook, Get("WorkbookProtectionMenu"), EditWorkbookProtectionAsync);
        var associations = Action(WorkbookCommand.RegisterFileAssociations, Get("FileAssociationsMenu"), RegisterFileAssociationsAsync);
        _clearCell = Action(WorkbookCommand.ClearCell, Get("ClearCell"), ClearCellAsync);
        var recalculate = Action(WorkbookCommand.Recalculate, Get("Recalculate"), RecalculateAsync);
        _worksheetProtection = Action(WorkbookCommand.ProtectWorksheet, Get("WorksheetProtectionMenu"), () =>
            _preview.SelectedWorksheet is { } sheet ? EditWorksheetProtectionAsync(sheet) : Task.CompletedTask);
        _documentActions = [save, saveAs, closeWorkbook, recalculate, workbookProtection];
        var addWorksheet = new WorksheetCommand(_ => CanAddWorksheet, _ => RunAsync(AddSheetAsync));
        var renameWorksheet = new WorksheetCommand(name => CanChangeWorksheetStructure && name is not null,
            name => RunAsync(() => RenameSheetAsync(name!)));
        var deleteWorksheet = new WorksheetCommand(name => CanChangeWorksheetStructure && name is not null && _hasMultipleWorksheets,
            name => RunAsync(() => DeleteSheetAsync(name!)));
        var changeWorksheetTabColor = new WorksheetCommand(
            name => !_busy && name is not null && _document?.CanChangeWorksheetTabColor(name) == true,
            name => RunAsync(() => EditWorksheetTabColorAsync(name!)));
        _worksheetCommands = [addWorksheet, renameWorksheet, deleteWorksheet, changeWorksheetTabColor];
        var tabs = Action(WorkbookCommand.ToggleWorksheetTabs, Get("ShowWorksheetTabs"), () =>
        {
            ToggleWorksheetTabs();
            return Task.CompletedTask;
        });
        tabs.ToggleType = MenuItemToggleType.CheckBox;
        tabs.Bind(MenuItem.IsCheckedProperty, _preview.GetObservable(WorksheetPreviewControl.ShowWorksheetTabsProperty));
        var exit = new MenuItem
        {
            Header = Get("Exit"),
            IsVisible = _commandOptions.IsVisible(WorkbookCommand.Exit, WorkbookCommandSurface.Menu),
        };
        exit.Click += async (_, _) => await _windows.ExitAsync();

        var menu = new Menu { Name = "WorkbookMenu" };
        AddMenuGroup(menu, Get("FileMenu"), newWorkbook, openWorkbook, save, saveAs, new Separator(),
            workbookProtection, associations, new Separator(), closeWorkbook, exit);
        AddMenuGroup(menu, Get("EditMenu"), _clearCell, recalculate, new Separator(), _worksheetProtection);
        AddMenuGroup(menu, Get("ViewMenu"), tabs);
        if (_commandOptions.IsVisible(WorkbookCommand.SwitchWorkbook, WorkbookCommandSurface.Menu))
            menu.Items.Add(_windowMenu);
        AutomationProperties.SetName(_address, Get("CellAddress"));
        AutomationProperties.SetName(_input, Get("CellValue"));
        AutomationProperties.SetLiveSetting(_message, AutomationLiveSetting.Polite);
        AutomationProperties.SetLiveSetting(_status, AutomationLiveSetting.Polite);

        _commandBar = new StackPanel();
        if (menu.Items.Count > 0) _commandBar.Children.Add(menu);
        if (BuildWorkbookTools(newWorkbook, openWorkbook, save, saveAs, recalculate, workbookProtection) is { } tools)
            _commandBar.Children.Add(FrameBar(tools, new Thickness(0, 1, 0, 1)));
        var inputBar = new Grid { ColumnDefinitions = new ColumnDefinitions("Auto,*"), Margin = new Thickness(10, 4) };
        _input.Margin = new Thickness(8, 0, 0, 0);
        Grid.SetColumn(_input, 1);
        inputBar.Children.Add(_address);
        inputBar.Children.Add(_input);
        _message.Margin = new Thickness(10, 4, 10, 9);
        var statusContent = new Grid { ColumnDefinitions = new ColumnDefinitions("*,Auto"), Margin = new Thickness(10, 4) };
        Grid.SetColumn(_selectionStatus, 1);
        statusContent.Children.Add(_status);
        statusContent.Children.Add(_selectionStatus);
        var statusBar = FrameBar(statusContent, new Thickness(0, 1, 0, 0));
        DockPanel.SetDock(_commandBar, Dock.Top);
        DockPanel.SetDock(inputBar, Dock.Top);
        DockPanel.SetDock(statusBar, Dock.Bottom);
        DockPanel.SetDock(_message, Dock.Bottom);
        Content = new DockPanel { Children = { _commandBar, inputBar, statusBar, _message, _preview } };

        _preview.PropertyChanged += (_, change) =>
        {
            if (change.Property == WorksheetPreviewControl.SelectedWorksheetProperty ||
                change.Property == WorksheetPreviewControl.ActiveCellAddressProperty ||
                change.Property == WorksheetPreviewControl.SelectionKindProperty ||
                change.Property == WorksheetPreviewControl.SelectedRangesProperty)
                QueueSelectionSync();
        };
        _preview.WorksheetContextRequested += OnWorksheetContextRequested;
        _input.TextChanged += (_, _) => UpdateCommands();
        _input.LostFocus += (_, _) => QueueSelectionSync();
        _input.KeyDown += (_, e) =>
        {
            if (e.Key == Key.Enter)
            {
                ApplyEditor();
                e.Handled = true;
            }
            else if (e.Key == Key.Escape)
            {
                LoadSelection(force: true);
                SetMessage(null);
                e.Handled = true;
            }
        };
        _address.KeyDown += (_, e) =>
        {
            if (e.Key != Key.Enter) return;
            GoToAddress();
            e.Handled = true;
        };
        AddHandler(KeyDownEvent, OnWorkbookKeyDown, RoutingStrategies.Tunnel);
        _preview.AddWorksheetCommand = addWorksheet;
        _preview.RenameWorksheetCommand = renameWorksheet;
        _preview.DeleteWorksheetCommand = deleteWorksheet;
        _preview.ChangeWorksheetTabColorCommand = changeWorksheetTabColor;
        SetDocument(document);
    }

    internal string? DocumentPath => _document?.FilePath;
    private string DocumentCaption => _document is null ? WorkbookWindows.ApplicationName :
        $"{(_document.FilePath is { } path ? Path.GetFileName(path) : Get("Untitled"))}{(_document.IsDirty || HasPendingEdit ? " *" : "")}";

    protected override void OnOpened(EventArgs e)
    {
        base.OnOpened(e);
        _windows.Changed += OnWindowsChanged;
        _windows.Register(this);
    }

    protected override void OnClosing(WindowClosingEventArgs e)
    {
        base.OnClosing(e);
        if (_closeApproved || (!_busy && !HasPendingEdit && _document?.IsDirty != true)) return;
        e.Cancel = true;
        if (_busy) return;
        _ = RunAsync(async () =>
        {
            if (!await CanLeaveDocumentAsync()) return;
            CloseApproved();
        });
    }

    protected override void OnClosed(EventArgs e)
    {
        _closed = true;
        _windows.Changed -= OnWindowsChanged;
        _windows.Unregister(this);
        _preview.Workbook = null;
        _document?.Dispose();
        _document = null;
        base.OnClosed(e);
    }

    private bool HasPendingEdit => _editorCell is not null &&
        !string.Equals(_input.Text ?? "", _initialInput, StringComparison.Ordinal);

    private static Border FrameBar(Control content, Thickness border) => new()
    {
        Child = content,
        BorderThickness = border,
        BorderBrush = new SolidColorBrush(Color.FromArgb(78, 105, 121, 142)),
        Background = new SolidColorBrush(Color.FromArgb(21, 105, 121, 142)),
    };

    private static void AddMenuGroup(Menu menu, string caption, params Control[] children)
    {
        var group = new MenuItem { Header = caption };
        var addSeparator = false;
        foreach (var child in children)
        {
            if (child is Separator)
            {
                addSeparator = group.Items.Count > 0;
                continue;
            }
            if (!child.IsVisible) continue;
            if (addSeparator) group.Items.Add(new Separator());
            addSeparator = false;
            group.Items.Add(child);
        }
        if (group.Items.Count > 0) menu.Items.Add(group);
    }

    private MenuItem Action(WorkbookCommand id, string caption, Func<Task> command,
        WorkbookCommandSurface surface = WorkbookCommandSurface.Menu, Key? key = null, KeyModifiers modifiers = KeyModifiers.None)
    {
        var menuItem = new MenuItem { Header = caption, IsVisible = _commandOptions.IsVisible(id, surface) };
        if (key is { } shortcut && _commandOptions.IsVisible(id, WorkbookCommandSurface.Shortcut))
        {
            var platformModifier = OperatingSystem.IsMacOS() ? KeyModifiers.Meta : KeyModifiers.Control;
            var gesture = new KeyGesture(shortcut, platformModifier | modifiers);
            menuItem.InputGesture = gesture;
            KeyBindings.Add(new KeyBinding
            {
                Gesture = gesture,
                Command = new WorksheetCommand(_ => menuItem.IsEnabled && !_busy, _ => RunAsync(command)),
            });
        }
        menuItem.Click += async (_, _) =>
        {
            if (_commandOptions.IsAllowed(id)) await RunAsync(command);
        };
        return menuItem;
    }

    private async Task RunAsync(Func<Task> command)
    {
        if (_busy || _closed) return;
        _busy = true;
        UpdateCommands();
        SetMessage(null);
        try
        {
            await command();
        }
        catch (Exception ex)
        {
            SetMessage(ex.Message);
        }
        finally
        {
            _busy = false;
            if (!_closed)
            {
                LoadSelection();
                UpdateCommands();
                _ = OpenActivatedFilesAsync();
            }
        }
    }

    private void SetDocument(DemoWorkbook? document)
    {
        var previous = _document;
        _preview.Workbook = null;
        _document = document;
        UpdateWorksheetCount();
        _preview.Workbook = document?.Workbook;
        previous?.Dispose();
        LoadSelection(force: true);
    }

    private void UpdateCommands()
    {
        var available = !_busy && _document is not null;
        var canEdit = available && _editorCell is { } cell && _document!.CanEditCell(cell.Sheet, cell.Address);
        var hasSheet = available && _preview.SelectedWorksheet is not null;
        _commandBar.IsEnabled = !_busy;
        _address.IsEnabled = hasSheet;
        _input.IsEnabled = canEdit && _commandOptions.IsAllowed(WorkbookCommand.EditCell);
        _clearCell.IsEnabled = canEdit;
        _worksheetProtection.IsEnabled = hasSheet;
        foreach (var action in _documentActions) action.IsEnabled = available;
        UpdateRibbonCommands(canEdit);
        foreach (var command in _worksheetCommands) command.Refresh();
        _preview.IsEnabled = !_busy;
        UpdateStatus();
        var title = _document is null ? WorkbookWindows.ApplicationName : $"{DocumentCaption} · {WorkbookWindows.ApplicationName}";
        if (Title == title) return;
        Title = title;
        _windows.NotifyChanged();
    }

    private void OnWindowsChanged(object? sender, EventArgs e)
    {
        if (!_commandOptions.IsVisible(WorkbookCommand.SwitchWorkbook, WorkbookCommandSurface.Menu)) return;
        _windowMenu.Items.Clear();
        var canSwitch = _windows.Windows.Count > 1;
        _windowMenu.Items.Add(CreateWindowAction(Get("NextWorkbook"), 1, KeyModifiers.Control, canSwitch));
        _windowMenu.Items.Add(CreateWindowAction(Get("PreviousWorkbook"), -1, KeyModifiers.Control | KeyModifiers.Shift, canSwitch));
        if (_windows.Windows.Count == 0) return;
        _windowMenu.Items.Add(new Separator());
        for (var index = 0; index < _windows.Windows.Count; index++)
        {
            var window = _windows.Windows[index];
            var item = new MenuItem
            {
                Header = $"{index + 1}  {window.DocumentCaption.Replace("_", "__", StringComparison.Ordinal)}",
                ToggleType = MenuItemToggleType.Radio,
                IsChecked = ReferenceEquals(window, this),
            };
            if (window.DocumentPath is { } path) ToolTip.SetTip(item, path);
            item.Click += (_, _) =>
            {
                TryCommitEdit();
                _windows.Activate(window);
            };
            _windowMenu.Items.Add(item);
        }
    }

    private MenuItem CreateWindowAction(string header, int direction, KeyModifiers modifiers, bool enabled)
    {
        var item = new MenuItem { Header = header, IsEnabled = enabled };
        if (_commandOptions.IsVisible(WorkbookCommand.SwitchWorkbook, WorkbookCommandSurface.Shortcut))
            item.InputGesture = new KeyGesture(Key.Tab, modifiers);
        item.Click += (_, _) => SwitchWindow(direction);
        return item;
    }

    private bool SwitchWindow(int direction)
    {
        if (_busy || _windows.Windows.Count < 2 || !_commandOptions.IsAllowed(WorkbookCommand.SwitchWorkbook)) return false;
        TryCommitEdit();
        return _windows.ActivateRelative(this, direction);
    }

    private void SetMessage(string? text)
    {
        _message.Text = text;
        _message.IsVisible = !string.IsNullOrEmpty(text);
    }

    private (string Sheet, string Address)? SelectedCell =>
        _preview.SelectionKind == WorksheetSelectionKind.Cell &&
        _preview.SelectedWorksheet is { } sheet && _preview.ActiveCellAddress is { } address ? (sheet, address) : null;

    private void QueueSelectionSync()
    {
        if (_syncQueued || _closed) return;
        _syncQueued = true;
        Dispatcher.UIThread.Post(() =>
        {
            _syncQueued = false;
            if (_busy || _closed) return;
            var wasEditing = HasPendingEdit;
            if (TryCommitEdit()) LoadSelection(force: wasEditing);
            UpdateStatus();
        }, DispatcherPriority.Background);
    }

    private void LoadSelection(bool force = false)
    {
        var cell = SelectedCell;
        if (!force && (HasPendingEdit || cell == _editorCell)) return;
        try
        {
            _initialInput = _document is not null && cell is { } selected
                ? _document.GetCellInput(selected.Sheet, selected.Address) : "";
            _editorCell = cell;
        }
        catch (Exception ex)
        {
            _editorCell = null;
            _initialInput = "";
            SetMessage(ex.Message);
        }
        _address.Text = SelectionLabel();
        _input.Text = _initialInput;
        UpdateCommands();
    }

    private bool TryCommitEdit()
    {
        if (!HasPendingEdit || _document is null || _editorCell is not { } cell)
            return true;
        try
        {
            var calculationError = _document.SetCellInput(cell.Sheet, cell.Address, _input.Text ?? "");
            _initialInput = _input.Text ?? "";
            _preview.Refresh();
            SetMessage(calculationError is null ? null : string.Format(Get("FormulaCalculationFailed"), calculationError));
            return true;
        }
        catch (Exception ex)
        {
            SetMessage(ex.Message);
            return false;
        }
        finally
        {
            UpdateCommands();
        }
    }

    private void ApplyEditor()
    {
        if (!_busy && TryCommitEdit()) LoadSelection(force: true);
    }

    private void GoToAddress()
    {
        if (_busy || _preview.SelectedWorksheet is not { } sheet || !TryCommitEdit()) return;
        try
        {
            var address = _address.Text?.Trim() ?? "";
            if (address.Contains('!') || !ExcelCell.IsValidAddress(address, allowAbsoluteAddressing: true))
                throw new ArgumentException(Get("InvalidCellAddress"));
            var cell = new ExcelCell(sheet, address, ExcelCell.ValueTypes.All);
            if (cell.RowIndex >= ExcelRowCount)
                throw new ArgumentException(Get("InvalidCellAddress"));
            if (_document?.CanSelectCell(sheet, address) == false)
                throw new InvalidOperationException(Get("ProtectedCellSelection"));
            _preview.SelectCell(cell.RowIndex, cell.ColumnIndex);
            LoadSelection(force: true);
            SetMessage(null);
        }
        catch (Exception ex)
        {
            SetMessage(ex.Message);
        }
    }

    private void OnWorkbookKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key == Key.Tab && (e.KeyModifiers == KeyModifiers.Control ||
                                 e.KeyModifiers == (KeyModifiers.Control | KeyModifiers.Shift)))
        {
            if (_commandOptions.IsVisible(WorkbookCommand.SwitchWorkbook, WorkbookCommandSurface.Shortcut))
                e.Handled = SwitchWindow(e.KeyModifiers.HasFlag(KeyModifiers.Shift) ? -1 : 1);
            return;
        }
        if (_busy || _input.IsFocused || _address.IsFocused ||
            e.Source is TextBox)
            return;
        var formatModifier = OperatingSystem.IsMacOS() ? KeyModifiers.Meta : KeyModifiers.Control;
        if (e.Key == Key.D1 && e.KeyModifiers == formatModifier && _formatCellTool.IsEnabled &&
            _commandOptions.IsVisible(WorkbookCommand.FormatCell, WorkbookCommandSurface.Shortcut))
        {
            _ = RunAsync(FormatActiveSelectionAsync);
            e.Handled = true;
            return;
        }
        if (e.KeyModifiers != KeyModifiers.None) return;
        if (e.Key == Key.F2 && _input.IsEnabled && _commandOptions.IsVisible(WorkbookCommand.EditCell, WorkbookCommandSurface.Shortcut))
        {
            _input.Focus();
            _input.SelectAll();
            e.Handled = true;
        }
        else if (e.Key == Key.Delete && _clearCell.IsEnabled && _commandOptions.IsVisible(WorkbookCommand.ClearCell, WorkbookCommandSurface.Shortcut))
        {
            _ = RunAsync(ClearCellAsync);
            e.Handled = true;
        }
    }

    private Task NewAsync()
    {
        TryCommitEdit();
        var document = DemoWorkbook.Create(_windows.FileFormats);
        if (_document is null) SetDocument(document);
        else _windows.Show(document);
        return Task.CompletedTask;
    }

    private async Task OpenAsync()
    {
        var options = WorkbookFileDialogs.CreateOpenOptions(_windows.FileFormats, Get("OpenDialog"), Get("WorkbookFileType"));
        var files = await StorageProvider.OpenFilePickerAsync(options);
        if (files.Count == 0) return;
        using var file = files[0];
        await OpenWorkbookPathAsync(LocalPath(file));
    }

    internal void EnqueueActivatedFile(string path)
    {
        if (_closed || !_commandOptions.IsAllowed(WorkbookCommand.OpenWorkbook)) return;
        _activatedFiles.Enqueue(path);
        _ = OpenActivatedFilesAsync();
    }

    private async Task OpenActivatedFilesAsync()
    {
        if (_openingActivatedFiles || _busy || _closed || _activatedFiles.Count == 0) return;
        _openingActivatedFiles = true;
        try
        {
            while (!_closed && _activatedFiles.TryDequeue(out var path))
                await RunAsync(() => OpenWorkbookPathAsync(path));
        }
        finally
        {
            _openingActivatedFiles = false;
        }
    }

    private async Task OpenWorkbookPathAsync(string path)
    {
        TryCommitEdit();
        if (_windows.FindOpenWorkbook(path) is { } openWindow)
        {
            _windows.Activate(openWindow);
            return;
        }
        if (_windows.IsSaving(path))
            throw new IOException(Get("FileSavingInAnotherWindow"));
        var document = await Task.Run(() => DemoWorkbook.Open(path, _windows.FileFormats));
        if (_windows.FindOpenWorkbook(path) is { } recentlyOpened)
        {
            document.Dispose();
            _windows.Activate(recentlyOpened);
            return;
        }
        if (_windows.IsSaving(path))
        {
            document.Dispose();
            throw new IOException(Get("FileSavingInAnotherWindow"));
        }
        if (_document is null || (_document.FilePath is null && !_document.IsDirty && !HasPendingEdit))
            SetDocument(document);
        else
            _windows.Show(document);
    }

    private async Task<bool> SaveAsync(bool forcePicker)
    {
        var command = forcePicker ? WorkbookCommand.SaveWorkbookAs : WorkbookCommand.SaveWorkbook;
        if (!_commandOptions.IsAllowed(command) || _document is not { } document || !TryCommitEdit()) return false;
        var path = document.FilePath;
        if (forcePicker || path is null)
        {
            var options = WorkbookFileDialogs.CreateSaveOptions(_windows.FileFormats, Get("SaveAsDialog"), Get("WorkbookFileType"),
                path is null ? Get("DefaultWorkbookName") : Path.GetFileNameWithoutExtension(path),
                path is null ? null : Path.GetExtension(path), document.FileKind);
            using var file = await StorageProvider.SaveFilePickerAsync(options);
            if (file is null) return false;
            path = LocalPath(file);
        }
        _windows.BeginSave(this, path);
        try
        {
            await Task.Run(() => document.Save(path));
        }
        finally
        {
            _windows.EndSave(path);
        }
        _windows.NotifyChanged();
        SetMessage(Get("WorkbookSaved"));
        return true;
    }

    private async Task RegisterFileAssociationsAsync()
    {
        await WorkbookFileAssociationSetup.RegisterAsync();
        SetMessage(Get(OperatingSystem.IsWindows() ? "WindowsFileAssociationsRegistered" : "FileAssociationsRegistered"));
    }

    private static string LocalPath(IStorageFile file) => file.TryGetLocalPath()
        ?? throw new IOException(Get("ChooseLocalFile"));

    private async Task CloseWorkbookAsync()
    {
        if (!await CanLeaveDocumentAsync()) return;
        if (_windows.Windows.Count > 1) CloseApproved();
        else SetDocument(null);
    }

    internal async Task<bool> ConfirmApplicationExitAsync()
    {
        if (_busy || _closed) return false;
        _busy = true;
        UpdateCommands();
        try
        {
            return await CanLeaveDocumentAsync();
        }
        catch (Exception ex)
        {
            SetMessage(ex.Message);
            return false;
        }
        finally
        {
            _busy = false;
            UpdateCommands();
        }
    }

    internal void CloseApproved()
    {
        _closeApproved = true;
        Close();
    }

    private async Task<bool> CanLeaveDocumentAsync()
    {
        if (_document?.IsDirty != true && !HasPendingEdit) return true;
        var name = _document?.FilePath is { } path ? Path.GetFileName(path) : Get("ThisWorkbook");
        var saveHere = _commandOptions.IsAllowed(WorkbookCommand.SaveWorkbook);
        if (!saveHere && !_commandOptions.IsAllowed(WorkbookCommand.SaveWorkbookAs))
        {
            var discard = await WorkbookDialogs.ConfirmAsync(this, Get("UnsavedChanges"), string.Format(Get("DiscardChangesQuestion"), name),
                (Get("Discard"), DocumentChoice.Discard), primaryIsDefault: false);
            return discard == DocumentChoice.Discard;
        }
        var choice = await WorkbookDialogs.ConfirmAsync(this, Get("UnsavedChanges"), string.Format(Get("SaveChangesQuestion"), name),
            (Get("Save"), DocumentChoice.Save), (Get("Discard"), DocumentChoice.Discard));
        return choice == DocumentChoice.Discard || choice == DocumentChoice.Save && await SaveAsync(forcePicker: !saveHere);
    }

    private Task ClearCellAsync()
    {
        if (SelectedCell is { } cell) WriteContextCell(cell.Sheet, cell.Address, "");
        return Task.CompletedTask;
    }

    private async Task AddSheetAsync()
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var name = await WorkbookDialogs.TextAsync(this, Get("AddWorksheet"), Get("WorksheetName"), "");
        if (name is null) return;
        document.AddWorksheet(name);
        SelectWorksheet(name);
    }

    private async Task RenameSheetAsync(string sheet)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var activeSheet = _preview.SelectedWorksheet;
        var name = await WorkbookDialogs.TextAsync(this, Get("RenameWorksheet"), Get("WorksheetName"), sheet);
        if (name is null) return;
        document.RenameWorksheet(sheet, name);
        SelectWorksheet(activeSheet == sheet ? name : activeSheet);
    }

    private async Task DeleteSheetAsync(string sheet)
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        var activeSheet = _preview.SelectedWorksheet;
        var choice = await WorkbookDialogs.ConfirmAsync(this, Get("DeleteWorksheet"), string.Format(Get("DeleteWorksheetQuestion"), sheet),
            (Get("DeleteWorksheet"), DocumentChoice.Discard), primaryIsDefault: false);
        if (choice != DocumentChoice.Discard) return;
        document.DeleteWorksheet(sheet);
        SelectWorksheet(activeSheet == sheet ? null : activeSheet);
    }

    private void SelectWorksheet(string? name)
    {
        UpdateWorksheetCount();
        _preview.Refresh();
        _preview.SelectedWorksheet = name;
        LoadSelection(force: true);
    }

    private void UpdateWorksheetCount() => _hasMultipleWorksheets = _document?.Workbook.GetWorksheetPreviewNames().Count > 1;

    private async Task RecalculateAsync()
    {
        if (_document is not { } document || !TryCommitEdit()) return;
        await Task.Run(document.Recalculate);
        _preview.Refresh();
        LoadSelection(force: true);
    }

    private sealed class WorksheetCommand(Func<string?, bool> canExecute, Func<string?, Task> execute) : ICommand
    {
        public event EventHandler? CanExecuteChanged;

        public bool CanExecute(object? parameter) => canExecute(parameter as string);

        public void Execute(object? parameter)
        {
            if (CanExecute(parameter)) _ = execute(parameter as string);
        }

        internal void Refresh() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
    }
}
