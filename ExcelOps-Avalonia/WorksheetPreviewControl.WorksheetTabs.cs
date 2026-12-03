using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Layout;
using Avalonia.Markup.Xaml.MarkupExtensions;
using Avalonia.Media;
using Avalonia.Styling;

namespace CompuMaster.Excel.Avalonia;

public sealed partial class WorksheetPreviewControl
{
    /// <summary>Identifies the <see cref="ShowCellStatus"/> styled property.</summary>
    public static readonly StyledProperty<bool> ShowCellStatusProperty =
        AvaloniaProperty.Register<WorksheetPreviewControl, bool>(nameof(ShowCellStatus), defaultValue: true);

    /// <summary>Gets or sets whether to show the active cell address and result beneath the worksheet.</summary>
    /// <remarks>The default is <see langword="true"/>. Empty and error messages are still shown when the cell status is hidden.</remarks>
    public bool ShowCellStatus
    {
        get => GetValue(ShowCellStatusProperty);
        set => SetValue(ShowCellStatusProperty, value);
    }

    private static GridLength WorksheetTabsColumnWidth(bool visible) => visible
        ? new GridLength(3, GridUnitType.Star)
        : new GridLength(0);

    private static Button CreateWorksheetTabButton(string name, string glyph) => new()
    {
        Name = name,
        Content = glyph,
        FontSize = 17,
        Margin = new Thickness(0, 0, 2, 0),
        Padding = new Thickness(1, 0),
        Width = 27,
        Height = 27,
        MinHeight = 24,
        MinWidth = 24,
        HorizontalContentAlignment = HorizontalAlignment.Center,
        VerticalContentAlignment = VerticalAlignment.Center,
        VerticalAlignment = VerticalAlignment.Center,
    };

    private static void SetWorksheetTabButtonLabel(Button button, string key)
    {
        var label = PreviewText(key);
        AutomationProperties.SetName(button, label);
        ToolTip.SetTip(button, label);
    }

    private Control CreateWorksheetTabLabel(string name)
    {
        var label = new TextBlock
        {
            Text = name,
            MaxWidth = 170,
            TextTrimming = TextTrimming.CharacterEllipsis,
            VerticalAlignment = VerticalAlignment.Center,
        };
        if (!_worksheetTabColors.TryGetValue(name, out var color))
            return label;

        var swatch = new Border
        {
            Name = "WorksheetTabColorSwatch",
            Width = 8,
            Height = 12,
            CornerRadius = new CornerRadius(2),
            Background = new SolidColorBrush(Color.FromRgb(color.R, color.G, color.B)),
            BorderBrush = new SolidColorBrush(Color.FromArgb(68, 96, 105, 117)),
            BorderThickness = new Thickness(1),
            VerticalAlignment = VerticalAlignment.Center,
        };
        return new StackPanel { Orientation = Orientation.Horizontal, Spacing = 6, Children = { swatch, label } };
    }

    private static void ApplyWorksheetTabStyles(TabStrip tabs)
    {
        tabs.Resources.ThemeDictionaries[ThemeVariant.Light] = CreateWorksheetTabPalette(
            "#E7EDF5", "#BBC8D9", "#FFFFFF", "#536F94");
        tabs.Resources.ThemeDictionaries[ThemeVariant.Dark] = CreateWorksheetTabPalette(
            "#333E4C", "#596A7D", "#242B34", "#8DA9CA");
        tabs.Styles.Add(new Style(selector => selector.OfType<TabStripItem>())
        {
            Setters =
            {
                new Setter(TabStripItem.MinHeightProperty, 28.0),
                new Setter(TabStripItem.MarginProperty, new Thickness(0, 0, 3, 0)),
                new Setter(TabStripItem.PaddingProperty, new Thickness(9, 2)),
                new Setter(TabStripItem.CornerRadiusProperty, new CornerRadius(5)),
                new Setter(TabStripItem.BorderThicknessProperty, new Thickness(1)),
                new Setter(TabStripItem.BackgroundProperty, new DynamicResourceExtension("WorksheetTabBackground")),
                new Setter(TabStripItem.BorderBrushProperty, new DynamicResourceExtension("WorksheetTabBorder")),
            },
        });
        tabs.Styles.Add(new Style(selector => selector.OfType<TabStripItem>().Class(":selected"))
        {
            Setters =
            {
                new Setter(TabStripItem.FontWeightProperty, FontWeight.SemiBold),
                new Setter(TabStripItem.BackgroundProperty, new DynamicResourceExtension("WorksheetSelectedTabBackground")),
                new Setter(TabStripItem.BorderBrushProperty, new DynamicResourceExtension("WorksheetSelectedTabBorder")),
            },
        });
    }

    private static ResourceDictionary CreateWorksheetTabPalette(string background, string border, string selected, string selectedBorder) => new()
    {
        ["WorksheetTabBackground"] = Brush.Parse(background),
        ["WorksheetTabBorder"] = Brush.Parse(border),
        ["WorksheetSelectedTabBackground"] = Brush.Parse(selected),
        ["WorksheetSelectedTabBorder"] = Brush.Parse(selectedBorder),
    };

    private void UpdateWorksheetTabNavigation()
    {
        var index = _worksheetTabs.SelectedIndex;
        _previousWorksheetButton.IsEnabled = index > 0;
        _nextWorksheetButton.IsEnabled = index >= 0 && index < _worksheetTabs.ItemCount - 1;
    }

    internal bool TryMoveWorksheet(int offset)
    {
        var selected = _worksheetTabs.SelectedIndex;
        var index = (long)selected + offset;
        if (selected < 0 || offset == 0 || index < 0 || index >= _worksheetTabs.ItemCount)
            return false;

        _worksheetTabs.SelectedIndex = (int)index;
        _worksheetTabs.ContainerFromIndex((int)index)?.BringIntoView();
        return true;
    }
}
