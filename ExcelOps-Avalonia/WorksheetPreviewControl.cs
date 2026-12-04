using System.Windows.Input;
using System.Globalization;
using System.Resources;
using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Controls.Templates;
using Avalonia.Data;
using Avalonia.Input;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using CompuMaster.Excel.ExcelOps;

namespace CompuMaster.Excel.Avalonia;

/// <summary>Displays the visible worksheets of an Open XML workbook in an Avalonia application.</summary>
/// <remarks>The host owns the workbook and must keep it open while it is assigned to this control.</remarks>
public sealed partial class WorksheetPreviewControl : UserControl
{
    private const int FullGridRows = WorksheetSelectionRange.MaximumRowCount;
    private const int FullGridColumns = WorksheetSelectionRange.MaximumColumnCount;
    private const double ScrollBarThickness = 18;
    private static readonly ResourceManager PreviewResources = new(
        "CompuMaster.Excel.Avalonia.WorksheetPreviewStrings", typeof(WorksheetPreviewControl).Assembly);

    /// <summary>Identifies the <see cref="Workbook"/> styled property.</summary>
    public static readonly StyledProperty<OpenXmlExcelDataOperations?> WorkbookProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, OpenXmlExcelDataOperations?>(nameof(Workbook));

    /// <summary>Identifies the <see cref="SelectedWorksheet"/> styled property.</summary>
    public static readonly StyledProperty<string?> SelectedWorksheetProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, string?>(nameof(SelectedWorksheet),
            defaultBindingMode: BindingMode.TwoWay);

    /// <summary>Identifies the <see cref="ShowFullGrid"/> styled property.</summary>
    public static readonly StyledProperty<bool> ShowFullGridProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, bool>(nameof(ShowFullGrid));

    /// <summary>Identifies the <see cref="ShowConditionalFormatting"/> styled property.</summary>
    public static readonly StyledProperty<bool> ShowConditionalFormattingProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, bool>(nameof(ShowConditionalFormatting));

    /// <summary>Identifies the <see cref="ShowWorksheetTabs"/> styled property.</summary>
    public static readonly StyledProperty<bool> ShowWorksheetTabsProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, bool>(nameof(ShowWorksheetTabs), defaultValue: true);

    /// <summary>Identifies the <see cref="CommandOptions"/> styled property.</summary>
    public static readonly StyledProperty<WorkbookCommandOptions> CommandOptionsProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, WorkbookCommandOptions>(nameof(CommandOptions),
            defaultValue: new WorkbookCommandOptions(), validate: static options => options is not null);

    /// <summary>Identifies the <see cref="AddWorksheetCommand"/> styled property.</summary>
    public static readonly StyledProperty<ICommand?> AddWorksheetCommandProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, ICommand?>(nameof(AddWorksheetCommand));

    /// <summary>Identifies the <see cref="RenameWorksheetCommand"/> styled property.</summary>
    public static readonly StyledProperty<ICommand?> RenameWorksheetCommandProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, ICommand?>(nameof(RenameWorksheetCommand));

    /// <summary>Identifies the <see cref="ChangeWorksheetTabColorCommand"/> styled property.</summary>
    public static readonly StyledProperty<ICommand?> ChangeWorksheetTabColorCommandProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, ICommand?>(nameof(ChangeWorksheetTabColorCommand));

    /// <summary>Identifies the <see cref="DeleteWorksheetCommand"/> styled property.</summary>
    public static readonly StyledProperty<ICommand?> DeleteWorksheetCommandProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, ICommand?>(nameof(DeleteWorksheetCommand));

    /// <summary>Identifies the <see cref="ActiveCellAddress"/> direct property.</summary>
    public static readonly DirectProperty<WorksheetPreviewControl, string?> ActiveCellAddressProperty =
        AvaloniaProperty.RegisterDirect<WorksheetPreviewControl, string?>(nameof(ActiveCellAddress),
            control => control.ActiveCellAddress);

    /// <summary>Identifies the <see cref="GridLineBrush"/> styled property.</summary>
    public static readonly StyledProperty<IBrush?> GridLineBrushProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, IBrush?>(nameof(GridLineBrush));

    /// <summary>Identifies the <see cref="SelectionBrush"/> styled property.</summary>
    public static readonly StyledProperty<IBrush?> SelectionBrushProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, IBrush?>(nameof(SelectionBrush));

    private readonly TabStrip _worksheetTabs;
    private readonly DockPanel _worksheetTabBar;
    private readonly ColumnDefinition _worksheetTabsColumn;
    private readonly Button _addWorksheetButton;
    private readonly Button _previousWorksheetButton;
    private readonly Button _nextWorksheetButton;
    private readonly ScrollBar _horizontalScrollBar;
    private readonly ScrollBar _verticalScrollBar;
    private readonly WorksheetPreviewGrid _surface;
    private readonly TextBlock _status;
    private IReadOnlyList<string> _worksheets = [];
    private IReadOnlyDictionary<string, System.Drawing.Color> _worksheetTabColors = new Dictionary<string, System.Drawing.Color>();
    private OpenXmlWorksheetPreviewInfo? _sheet;
    private WorksheetPreviewReader? _reader;
    private PreviewCellAddress? _activeCell;
    private string? _activeCellAddress;
    private string? _previewMessageKey;
    private bool _pickInitialCell;
    private bool _updatingSelection;
    private bool _viewportUpdateQueued;

    /// <summary>Initializes an empty worksheet preview.</summary>
    public WorksheetPreviewControl()
    {
        ClipToBounds = true;
        _worksheetTabs = new TabStrip
        {
            Name = "WorksheetTabs",
            AutoScrollToSelectedItem = true,
            ItemsPanel = new FuncTemplate<Panel?>(() => new StackPanel { Orientation = Orientation.Horizontal }),
            ItemTemplate = new FuncDataTemplate<string>((name, _) => CreateWorksheetTabLabel(name ?? string.Empty)),
        };
        ApplyWorksheetTabStyles(_worksheetTabs);
        var tabsScrollViewer = new ScrollViewer
        {
            Name = "WorksheetTabScrollViewer",
            HorizontalScrollBarVisibility = ScrollBarVisibility.Hidden,
            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled,
            AllowAutoHide = false,
            Content = _worksheetTabs,
        };
        _previousWorksheetButton = CreateWorksheetTabButton("WorksheetPreviousButton", "‹");
        _previousWorksheetButton.IsEnabled = false;
        _nextWorksheetButton = CreateWorksheetTabButton("WorksheetNextButton", "›");
        _nextWorksheetButton.IsEnabled = false;
        _addWorksheetButton = CreateWorksheetTabButton("WorksheetAddButton", "+");
        UpdateAddWorksheetAction();

        _worksheetTabBar = new DockPanel
        {
            HorizontalAlignment = HorizontalAlignment.Left,
            IsVisible = ShowWorksheetTabs,
        };
        DockPanel.SetDock(_previousWorksheetButton, Dock.Left);
        DockPanel.SetDock(_nextWorksheetButton, Dock.Left);
        DockPanel.SetDock(_addWorksheetButton, Dock.Right);
        _worksheetTabBar.Children.Add(_previousWorksheetButton);
        _worksheetTabBar.Children.Add(_nextWorksheetButton);
        _worksheetTabBar.Children.Add(_addWorksheetButton);
        _worksheetTabBar.Children.Add(tabsScrollViewer);

        _horizontalScrollBar = new ScrollBar
        {
            Name = "WorksheetHorizontalScrollBar",
            Orientation = Orientation.Horizontal,
            AllowAutoHide = false,
            MinHeight = ScrollBarThickness,
            Margin = new Thickness(6, 0, 0, 0),
            VerticalAlignment = VerticalAlignment.Center,
            Maximum = 0,
            IsEnabled = false,
        };
        _verticalScrollBar = new ScrollBar
        {
            Name = "WorksheetVerticalScrollBar",
            Orientation = Orientation.Vertical,
            AllowAutoHide = false,
            MinWidth = ScrollBarThickness,
            Maximum = 0,
            IsEnabled = false,
        };
        _surface = new WorksheetPreviewGrid(this) { Name = "WorksheetGrid" };
        _status = new TextBlock
        {
            Name = "WorksheetCellStatus",
            Margin = new Thickness(8, 5),
            TextTrimming = TextTrimming.CharacterEllipsis,
            IsVisible = ShowCellStatus,
        };
        AutomationProperties.SetLiveSetting(_status, AutomationLiveSetting.Polite);

        var viewport = new Grid { ColumnDefinitions = new ColumnDefinitions("*,Auto") };
        Grid.SetColumn(_verticalScrollBar, 1);
        viewport.Children.Add(_surface);
        viewport.Children.Add(_verticalScrollBar);

        _worksheetTabsColumn = new ColumnDefinition { Width = WorksheetTabsColumnWidth(ShowWorksheetTabs) };
        var footer = new Grid { Name = "WorksheetPreviewFooter", MinHeight = 32, Margin = new Thickness(5, 2, 0, 2) };
        footer.ColumnDefinitions.Add(_worksheetTabsColumn);
        footer.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(2, GridUnitType.Star) });
        Grid.SetColumn(_horizontalScrollBar, 1);
        footer.Children.Add(_worksheetTabBar);
        footer.Children.Add(_horizontalScrollBar);

        var layout = new Grid { RowDefinitions = new RowDefinitions("*,Auto,Auto") };
        ApplyScrollBarResources(layout.Resources);
        Grid.SetRow(footer, 1);
        Grid.SetRow(_status, 2);
        layout.Children.Add(viewport);
        layout.Children.Add(footer);
        layout.Children.Add(_status);
        Content = layout;

        _worksheetTabs.SelectionChanged += (_, _) =>
        {
            if (!_updatingSelection && _worksheetTabs.SelectedItem is string name)
                SetCurrentValue(SelectedWorksheetProperty, name);
            UpdateWorksheetTabNavigation();
        };
        _previousWorksheetButton.Click += (_, _) => TryMoveWorksheet(-1);
        _nextWorksheetButton.Click += (_, _) => TryMoveWorksheet(1);
        _worksheetTabs.ContainerPrepared += (_, e) =>
        {
            if (_worksheetTabs.ItemFromContainer(e.Container) is string name)
                SetWorksheetTabMenu(e.Container, name);
        };
        _worksheetTabs.ContainerClearing += (_, e) => ClearWorksheetTabMenu(e.Container);
        _worksheetTabs.KeyDown += OnWorksheetTabsKeyDown;
        _horizontalScrollBar.ValueChanged += (_, _) => QueueViewportUpdate();
        _verticalScrollBar.ValueChanged += (_, _) => QueueViewportUpdate();
        _surface.SizeChanged += (_, _) => QueueViewportUpdate();
        ActualThemeVariantChanged += (_, _) => _surface.InvalidateVisual();
        ApplyLocalizedLabels();
        UpdateStatus();
    }

    private static string PreviewText(string key) => PreviewResources.GetString(key, CultureInfo.CurrentUICulture) ?? key;

    private void ApplyLocalizedLabels()
    {
        AutomationProperties.SetName(_worksheetTabs, PreviewText("Worksheets"));
        SetWorksheetTabButtonLabel(_previousWorksheetButton, "PreviousWorksheet");
        SetWorksheetTabButtonLabel(_nextWorksheetButton, "NextWorksheet");
        SetWorksheetTabButtonLabel(_addWorksheetButton, "AddWorksheet");
        AutomationProperties.SetName(_horizontalScrollBar, PreviewText("WorksheetHorizontalScroll"));
        AutomationProperties.SetName(_verticalScrollBar, PreviewText("WorksheetVerticalScroll"));
    }

    private static void ApplyScrollBarResources(IResourceDictionary resources)
    {
        // The Fluent template reads these local resources for the expanded track and thumb.
        resources["ScrollBarSize"] = ScrollBarThickness;
        resources.ThemeDictionaries[ThemeVariant.Light] = CreateScrollBarPalette(
            "#E3E9F0", "#B6C2D0", "#556678", "#415468", "#334559", "#A5B2BF");
        resources.ThemeDictionaries[ThemeVariant.Dark] = CreateScrollBarPalette(
            "#29323D", "#516071", "#A7B7C7", "#BFCCDA", "#D6E0EB", "#617081");
    }

    private static ResourceDictionary CreateScrollBarPalette(string track, string stroke, string thumb,
        string hover, string pressed, string disabled) => new()
    {
        ["ScrollBarBackgroundPointerOver"] = Brush.Parse(track),
        ["ScrollBarTrackFillPointerOver"] = Brush.Parse(track),
        ["ScrollBarTrackStrokePointerOver"] = Brush.Parse(stroke),
        ["ScrollBarThumbBackgroundColor"] = Brush.Parse(thumb),
        ["ScrollBarThumbFillPointerOver"] = Brush.Parse(hover),
        ["ScrollBarThumbFillPressed"] = Brush.Parse(pressed),
        ["ScrollBarThumbFillDisabled"] = Brush.Parse(disabled),
    };

    /// <summary>Gets or sets the open workbook displayed by the control.</summary>
    /// <remarks>Set this property on the UI thread after opening the workbook. The control does not dispose it.</remarks>
    public OpenXmlExcelDataOperations? Workbook
    {
        get => GetValue(WorkbookProperty);
        set => SetValue(WorkbookProperty, value);
    }

    /// <summary>Gets or sets the name of the visible worksheet to display.</summary>
    /// <remarks>If the name is absent from the workbook's visible worksheets, the first visible worksheet is selected.</remarks>
    public string? SelectedWorksheet
    {
        get => GetValue(SelectedWorksheetProperty);
        set => SetValue(SelectedWorksheetProperty, value);
    }

    /// <summary>Gets or sets whether the view can scroll into unused rows and columns.</summary>
    /// <remarks>The default displays the used area. The full grid is still read and drawn in bounded regions.</remarks>
    public bool ShowFullGrid
    {
        get => GetValue(ShowFullGridProperty);
        set => SetValue(ShowFullGridProperty, value);
    }

    /// <summary>Gets or sets whether to show supported conditional cell styles.</summary>
    /// <remarks>The default displays base styles. When enabled, classic cell-value comparisons with literal
    /// operands can affect appearance using stored values. This property does not recalculate formulas.</remarks>
    public bool ShowConditionalFormatting
    {
        get => GetValue(ShowConditionalFormattingProperty);
        set => SetValue(ShowConditionalFormattingProperty, value);
    }

    /// <summary>Gets or sets whether to show the worksheet tab bar. The default is <see langword="true"/>.</summary>
    /// <remarks>The host can assign <see cref="SelectedWorksheet"/> when the tab bar is hidden.</remarks>
    public bool ShowWorksheetTabs
    {
        get => GetValue(ShowWorksheetTabsProperty);
        set => SetValue(ShowWorksheetTabsProperty, value);
    }

    /// <summary>Gets or sets the command options applied to actions offered by the preview.</summary>
    /// <remarks>The default allows all supported commands on every surface. Assign a new instance to change the options.</remarks>
    /// <exception cref="ArgumentException">The assigned value is null.</exception>
    public WorkbookCommandOptions CommandOptions
    {
        get => GetValue(CommandOptionsProperty);
        set => SetValue(CommandOptionsProperty, value);
    }

    /// <summary>Gets or sets the host command offered by the add worksheet button.</summary>
    /// <remarks>The button is shown when a command is supplied and allowed for worksheet tabs by <see cref="CommandOptions"/>.
    /// The command receives a null parameter. Call <see cref="Refresh"/> after changing the workbook.</remarks>
    public ICommand? AddWorksheetCommand
    {
        get => GetValue(AddWorksheetCommandProperty);
        set => SetValue(AddWorksheetCommandProperty, value);
    }

    /// <summary>Gets or sets the host command offered by the worksheet tab's Rename action.</summary>
    /// <remarks>The action honors the context menu mask in <see cref="CommandOptions"/>.
    /// The command receives the target worksheet name as a string. Call <see cref="Refresh"/> after changing the workbook.</remarks>
    public ICommand? RenameWorksheetCommand
    {
        get => GetValue(RenameWorksheetCommandProperty);
        set => SetValue(RenameWorksheetCommandProperty, value);
    }

    /// <summary>Gets or sets the host command offered by the worksheet tab's color action.</summary>
    /// <remarks>The action honors the context menu mask in <see cref="CommandOptions"/>.
    /// The command receives the target worksheet name as a string. Call <see cref="Refresh"/> after changing the color.</remarks>
    public ICommand? ChangeWorksheetTabColorCommand
    {
        get => GetValue(ChangeWorksheetTabColorCommandProperty);
        set => SetValue(ChangeWorksheetTabColorCommandProperty, value);
    }

    /// <summary>Gets or sets the host command offered by the worksheet tab's Delete action.</summary>
    /// <remarks>The action honors the context menu mask in <see cref="CommandOptions"/>.
    /// The command receives the target worksheet name as a string. Call <see cref="Refresh"/> after changing the workbook.</remarks>
    public ICommand? DeleteWorksheetCommand
    {
        get => GetValue(DeleteWorksheetCommandProperty);
        set => SetValue(DeleteWorksheetCommandProperty, value);
    }

    /// <summary>Gets the A1 address of the active cell, or <see langword="null"/> when the preview has no active cell.</summary>
    public string? ActiveCellAddress => _activeCellAddress;

    /// <summary>Gets or sets the worksheet grid line brush. A null value uses the current theme's default.</summary>
    public IBrush? GridLineBrush
    {
        get => GetValue(GridLineBrushProperty);
        set => SetValue(GridLineBrushProperty, value);
    }

    /// <summary>Gets or sets the active cell outline brush. A null value uses the current theme's accent.</summary>
    public IBrush? SelectionBrush
    {
        get => GetValue(SelectionBrushProperty);
        set => SetValue(SelectionBrushProperty, value);
    }

    /// <summary>Refreshes the preview after the host changes the assigned workbook.</summary>
    /// <remarks>Call on the UI thread. The control retains the selection and scroll position when the current worksheet is still available.
    /// The control also refreshes its labels using <see cref="CultureInfo.CurrentUICulture"/>.</remarks>
    public void Refresh()
    {
        ApplyLocalizedLabels();
        RefreshWorksheets(preservePosition: true);
        RefreshWorksheetTabMenus();
    }

    /// <summary>Moves the selection to a worksheet cell and scrolls it into view.</summary>
    /// <param name="rowIndex">The zero-based worksheet row within the displayed area.</param>
    /// <param name="columnIndex">The zero-based worksheet column within the displayed area.</param>
    /// <remarks>If the requested cell is hidden, the selection follows the nearest visible cell in the direction of travel.
    /// A target that cannot be selected under worksheet protection leaves the current selection unchanged.</remarks>
    /// <exception cref="InvalidOperationException">The control has no visible worksheet.</exception>
    /// <exception cref="ArgumentOutOfRangeException">The requested row or column is outside the displayed area.</exception>
    public void SelectCell(int rowIndex, int columnIndex)
    {
        var reader = _reader ?? throw new InvalidOperationException(PreviewText("NoActiveWorksheet"));
        if (rowIndex < 0 || rowIndex >= reader.RowCount)
            throw new ArgumentOutOfRangeException(nameof(rowIndex));
        if (columnIndex < 0 || columnIndex >= reader.ColumnCount)
            throw new ArgumentOutOfRangeException(nameof(columnIndex));
        Navigate(new PreviewCellAddress(rowIndex, columnIndex));
    }

    /// <inheritdoc/>
    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);
        if (_surface is null)
            return;

        if (change.Property == WorkbookProperty)
            RefreshWorksheets(preservePosition: false);
        else if (change.Property == SelectedWorksheetProperty && !_updatingSelection && Workbook is not null)
            ApplyWorksheet(SelectedWorksheet, preservePosition: false);
        else if ((change.Property == ShowFullGridProperty || change.Property == ShowConditionalFormattingProperty) && Workbook is not null)
            ApplyWorksheet(SelectedWorksheet, preservePosition: true);
        else if (change.Property == ShowWorksheetTabsProperty)
        {
            _worksheetTabBar.IsVisible = ShowWorksheetTabs;
            _worksheetTabsColumn.Width = WorksheetTabsColumnWidth(ShowWorksheetTabs);
        }
        else if (change.Property == ShowCellStatusProperty)
            UpdateStatus();
        else if (change.Property == AddWorksheetCommandProperty)
            UpdateAddWorksheetAction();
        else if (change.Property == CommandOptionsProperty)
        {
            UpdateAddWorksheetAction();
            RefreshWorksheetTabMenus();
        }
        else if (change.Property == RenameWorksheetCommandProperty || change.Property == DeleteWorksheetCommandProperty ||
                 change.Property == ChangeWorksheetTabColorCommandProperty)
            RefreshWorksheetTabMenus();
        else if (change.Property == GridLineBrushProperty || change.Property == SelectionBrushProperty ||
                 change.Property == BackgroundProperty || change.Property == ForegroundProperty ||
                 change.Property == FontFamilyProperty || change.Property == FontSizeProperty)
            _surface.InvalidateVisual();
    }

    private void OnWorksheetTabsKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.KeyModifiers != KeyModifiers.None || e.Source is not TabStripItem || _worksheetTabs.ItemCount == 0)
            return;

        var direction = FlowDirection == FlowDirection.RightToLeft ? -1 : 1;
        int? target = e.Key switch
        {
            Key.Left => _worksheetTabs.SelectedIndex - direction,
            Key.Right => _worksheetTabs.SelectedIndex + direction,
            Key.Home => 0,
            Key.End => _worksheetTabs.ItemCount - 1,
            _ => null,
        };
        if (target is not { } index)
            return;

        _worksheetTabs.SelectedIndex = Math.Clamp(index, 0, _worksheetTabs.ItemCount - 1);
        _worksheetTabs.ContainerFromIndex(_worksheetTabs.SelectedIndex)?.Focus(NavigationMethod.Directional);
        e.Handled = true;
    }

    private void RefreshWorksheetTabMenus()
    {
        for (var index = 0; index < _worksheetTabs.ItemCount; index++)
        {
            if (_worksheetTabs.ContainerFromIndex(index) is { } tab && _worksheetTabs.ItemFromContainer(tab) is string name)
                SetWorksheetTabMenu(tab, name);
        }
    }

    private void UpdateAddWorksheetAction()
    {
        var command = CommandOptions.IsVisible(WorkbookCommand.AddWorksheet, WorkbookCommandSurface.WorksheetTabs)
            ? AddWorksheetCommand
            : null;
        _addWorksheetButton.Command = command;
        _addWorksheetButton.IsVisible = command is not null;
    }

    private void SetWorksheetTabMenu(Control tab, string name)
    {
        ClearWorksheetTabMenu(tab);
        var rename = CommandOptions.IsVisible(WorkbookCommand.RenameWorksheet, WorkbookCommandSurface.ContextMenu)
            ? RenameWorksheetCommand
            : null;
        var color = CommandOptions.IsVisible(WorkbookCommand.ChangeWorksheetTabColor, WorkbookCommandSurface.ContextMenu)
            ? ChangeWorksheetTabColorCommand
            : null;
        var delete = CommandOptions.IsVisible(WorkbookCommand.DeleteWorksheet, WorkbookCommandSurface.ContextMenu)
            ? DeleteWorksheetCommand
            : null;
        if (rename is null && color is null && delete is null)
            return;

        var menu = new ContextMenu();
        if (rename is not null)
            menu.Items.Add(new MenuItem { Header = PreviewText("RenameWorksheet"), CommandParameter = name, Command = rename });
        if (color is not null)
        {
            menu.Items.Add(new MenuItem
            {
                Name = "WorksheetTabColorMenuItem",
                Header = PreviewText("ChangeWorksheetTabColor"),
                CommandParameter = name,
                Command = color,
            });
        }
        if (delete is not null)
            menu.Items.Add(new MenuItem { Header = PreviewText("DeleteWorksheet"), CommandParameter = name, Command = delete });
        tab.ContextMenu = menu;
    }

    private static void ClearWorksheetTabMenu(Control tab)
    {
        tab.ContextMenu?.Close();
        tab.ContextMenu = null;
    }

    internal bool IsDarkTheme => ActualThemeVariant == ThemeVariant.Dark;

    internal OpenXmlWorksheetPreviewInfo? Worksheet => _sheet;

    internal PreviewCellAddress? ActiveCell => _activeCell;

    internal void Navigate(PreviewCellAddress address, bool extendSelection = false)
    {
        if (_sheet is not { } sheet || _reader is not { } reader)
            return;

        var current = _selectionFocus ?? new PreviewCellAddress(-1, -1);
        var row = Math.Clamp(address.Row, 0, reader.RowCount - 1);
        var column = Math.Clamp(address.Column, 0, reader.ColumnCount - 1);
        if (extendSelection && SelectionKind == WorksheetSelectionKind.Row)
            column = current.Column;
        if (extendSelection && SelectionKind == WorksheetSelectionKind.Column)
            row = current.Row;

        try
        {
            if (row != current.Row)
                row = ResolveVisibleIndex(row, current.Row, reader.RowCount, direction => reader.FindVisibleRow(row, column, direction));
            if (row < 0)
                return;
            if (column != current.Column)
                column = ResolveVisibleIndex(column, current.Column, reader.ColumnCount,
                    direction => reader.FindVisibleColumn(row, column, direction));
            if (column < 0)
                return;
        }
        catch (Exception ex) when (IsPreviewException(ex))
        {
            _previewMessageKey = "WorksheetAreaUnreadable";
            UpdateStatus();
            return;
        }

        var target = new PreviewCellAddress(row, column);
        if (!(extendSelection ? TryExtendSelection(target) : TryActivateSelection(WorksheetSelectionKind.Cell, target)))
            return;
        if (row >= sheet.FrozenRows && !_surface.HasRow(row))
            _verticalScrollBar.Value = row;
        if (column >= sheet.FrozenColumns && !_surface.HasColumn(column))
            _horizontalScrollBar.Value = column;
    }

    private static int ResolveVisibleIndex(int requested, int previous, int count, Func<int, int> find)
    {
        var direction = requested > previous ? 1 : -1;
        var found = find(direction);
        if (found < 0 && (requested == 0 || requested == count - 1))
            found = find(-direction);
        return found >= 0 ? found : previous;
    }

    internal bool ScrollBy(Vector delta, bool horizontal)
    {
        if ((horizontal || delta.Y == 0) && (delta.X != 0 || delta.Y != 0))
            return ScrollBy(_horizontalScrollBar, delta.X != 0 ? delta.X : delta.Y);

        if (delta.Y != 0)
            return ScrollBy(_verticalScrollBar, delta.Y);

        return false;
    }

    private static bool ScrollBy(ScrollBar bar, double delta)
    {
        var old = bar.Value;
        bar.Value = Math.Clamp(old - Math.Sign(delta) * Math.Max(1, Math.Round(Math.Abs(delta) * 3)),
            bar.Minimum, bar.Maximum);
        return !bar.Value.Equals(old);
    }

    private void RefreshWorksheets(bool preservePosition)
    {
        var previousSheet = preservePosition ? SelectedWorksheet : null;
        _worksheets = [];
        _worksheetTabColors = new Dictionary<string, System.Drawing.Color>();
        _previewMessageKey = null;
        try
        {
            if (Workbook is { } workbook)
            {
                _worksheets = workbook.GetWorksheetPreviewNames();
                _worksheetTabColors = workbook.GetWorksheetPreviewTabColors();
            }
        }
        catch (Exception ex) when (IsPreviewException(ex))
        {
            _previewMessageKey = "WorkbookPreviewUnavailable";
        }

        _updatingSelection = true;
        try
        {
            _worksheetTabs.ItemsSource = _worksheets;
        }
        finally
        {
            _updatingSelection = false;
        }

        _worksheetTabs.IsEnabled = _worksheets.Count > 0;
        ApplyWorksheet(SelectedWorksheet, preservePosition && previousSheet is not null &&
            _worksheets.Contains(previousSheet, StringComparer.Ordinal));
        UpdateWorksheetTabNavigation();
    }

    private void ApplyWorksheet(string? requested, bool preservePosition)
    {
        var name = _worksheets.FirstOrDefault(sheet => string.Equals(sheet, requested, StringComparison.OrdinalIgnoreCase))
            ?? _worksheets.FirstOrDefault();
        _updatingSelection = true;
        try
        {
            SetCurrentValue(SelectedWorksheetProperty, name);
            _worksheetTabs.SelectedItem = name;
        }
        finally
        {
            _updatingSelection = false;
        }

        _surface.SetViewport(null);
        _sheet = null;
        _reader = null;
        _selectionPermissions = null;
        if (name is not null && Workbook is { } workbook)
        {
            _previewMessageKey = null;
            try
            {
                _sheet = workbook.GetWorksheetPreviewInfo(name);
                _selectionPermissions = workbook.GetWorksheetAllowedActions(name);
                _reader = new WorksheetPreviewReader(workbook, name,
                    ShowFullGrid ? FullGridRows : _sheet.RowCount,
                    ShowFullGrid ? FullGridColumns : _sheet.ColumnCount,
                    ShowConditionalFormatting);
            }
            catch (Exception ex) when (IsPreviewException(ex))
            {
                _sheet = null;
                _previewMessageKey = "WorksheetPreviewUnavailable";
            }
        }

        ConfigureScrollBar(_verticalScrollBar, _sheet?.FrozenRows ?? 0, _reader?.RowCount ?? 0, preservePosition);
        ConfigureScrollBar(_horizontalScrollBar, _sheet?.FrozenColumns ?? 0, _reader?.ColumnCount ?? 0, preservePosition);
        if (_reader is { } reader && preservePosition && CanRetainSelection(reader))
        {
            _pickInitialCell = false;
            UpdateStatus();
        }
        else if (_reader is { } nextReader)
        {
            var old = preservePosition ? _activeCell ?? default : default;
            var target = new PreviewCellAddress(Math.Clamp(old.Row, 0, nextReader.RowCount - 1),
                Math.Clamp(old.Column, 0, nextReader.ColumnCount - 1));
            if (!TryActivateSelection(WorksheetSelectionKind.Cell, target))
                ClearSelection();
            _pickInitialCell = !preservePosition || _activeCell is null;
        }
        else
        {
            _pickInitialCell = false;
            ClearSelection();
        }

        QueueViewportUpdate();
    }

    private static void ConfigureScrollBar(ScrollBar bar, int frozen, int count, bool preservePosition)
    {
        var old = bar.Value;
        bar.Minimum = 0;
        bar.Maximum = Math.Max(0, count - 1);
        bar.Minimum = Math.Min(frozen, bar.Maximum);
        bar.IsEnabled = bar.Maximum > bar.Minimum;
        bar.Value = preservePosition ? Math.Clamp(old, bar.Minimum, bar.Maximum) : bar.Minimum;
    }

    private void QueueViewportUpdate()
    {
        if (_viewportUpdateQueued)
            return;

        _viewportUpdateQueued = true;
        Dispatcher.UIThread.Post(UpdateViewport, DispatcherPriority.Background);
    }

    private void UpdateViewport()
    {
        _viewportUpdateQueued = false;
        if (_reader is not { } reader || _sheet is not { } sheet)
            return;

        var width = _surface.Bounds.Width;
        var height = _surface.Bounds.Height;
        if (width <= WorksheetPreviewGrid.RowHeaderWidth || height <= WorksheetPreviewGrid.ColumnHeaderHeight)
        {
            _surface.SetViewport(null);
            return;
        }

        try
        {
            var viewport = WorksheetPreviewViewport.Read(reader, sheet,
                (int)_verticalScrollBar.Value, (int)_horizontalScrollBar.Value,
                height - WorksheetPreviewGrid.ColumnHeaderHeight, width - WorksheetPreviewGrid.RowHeaderWidth);
            _surface.SetViewport(viewport);
            _verticalScrollBar.ViewportSize = viewport.Rows.Count(item => item.Index >= sheet.FrozenRows);
            _verticalScrollBar.LargeChange = Math.Max(1, _verticalScrollBar.ViewportSize - 1);
            _horizontalScrollBar.ViewportSize = viewport.Columns.Count(item => item.Index >= sheet.FrozenColumns);
            _horizontalScrollBar.LargeChange = Math.Max(1, _horizontalScrollBar.ViewportSize - 1);
            _previewMessageKey = null;
            if (_pickInitialCell && viewport.Rows.Count > 0 && viewport.Columns.Count > 0)
            {
                _pickInitialCell = false;
                var first = new PreviewCellAddress(viewport.Rows[0].Index, viewport.Columns[0].Index);
                if (!TryActivateSelection(WorksheetSelectionKind.Cell, _surface.GetMerge(first)?.Anchor ?? first))
                    ClearSelection();
            }
            if (SelectionKind == WorksheetSelectionKind.Cell && _activeCell is { } active &&
                _surface.GetMerge(active) is { } merge && merge.Anchor != active && !TryActivateSelection(WorksheetSelectionKind.Cell, merge.Anchor))
                ClearSelection();
        }
        catch (Exception ex) when (IsPreviewException(ex))
        {
            _surface.SetViewport(null);
            _previewMessageKey = "WorksheetAreaUnreadable";
        }

        UpdateStatus();
    }

    private static bool IsPreviewException(Exception exception) =>
        exception is IOException or ArgumentException or InvalidOperationException or NotSupportedException
            or FormatException or OverflowException;

    private void UpdateStatus()
    {
        if (_previewMessageKey is { } messageKey)
            _status.Text = PreviewText(messageKey);
        else if (_activeCell is { } active && _activeCellAddress is { } address)
        {
            var cell = _surface.GetCell(active);
            var display = cell?.IsFormulaResultMissing == true ? PreviewText("FormulaResultUnavailable") : cell?.Text;
            _status.Text = string.IsNullOrEmpty(display) ? address : $"{address}  {display}";
        }
        else
            _status.Text = PreviewText(Workbook is null ? "NoWorkbookSelected" : "NoVisibleWorksheet");

        _status.IsVisible = ShowCellStatus || _activeCell is null || _previewMessageKey is not null;
        AutomationProperties.SetName(_status, _status.Text);
        var gridName = _activeCell is null
            ? PreviewText("WorksheetGrid")
            : string.Format(CultureInfo.CurrentUICulture, PreviewText("WorksheetGridWithStatus"), _status.Text);
        AutomationProperties.SetName(_surface, gridName);
    }
}
