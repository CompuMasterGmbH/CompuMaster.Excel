using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Layout;
using Avalonia.Media;
using CompuMaster.Excel.ExcelOps;
using System.Globalization;
using DrawingColor = System.Drawing.Color;
using static SpreadsheetPreviewSample.DemoText;

namespace SpreadsheetPreviewSample;

internal enum DocumentChoice
{
    Cancel,
    Save,
    Discard,
    Apply,
}

internal sealed record CellFormatOptions(string NumberFormat, bool Bold, bool Italic, bool WrapText, bool Locked);

internal sealed record WorksheetProtectionOptions(bool Protected, bool SelectLocked, bool SelectUnlocked);
internal sealed record WorksheetTabColorChoice(DrawingColor? Color);

internal static class WorkbookDialogs
{
    private static readonly (string Name, string Hex)[] TabColorPalette =
    [
        ("TabColorRed", "#DA4242"),
        ("TabColorOrange", "#E6812C"),
        ("TabColorYellow", "#F1C644"),
        ("TabColorGreen", "#59A45C"),
        ("TabColorTeal", "#138C8B"),
        ("TabColorBlue", "#3276B2"),
        ("TabColorPurple", "#8755AD"),
        ("TabColorGray", "#79828E"),
    ];

    internal static Task<DocumentChoice> ConfirmAsync(Window owner, string title, string prompt,
        (string Text, DocumentChoice Choice) primary, (string Text, DocumentChoice Choice)? secondary = null,
        bool primaryIsDefault = true)
    {
        var dialog = Create(title);
        var actions = ButtonBar();
        actions.Children.Add(CloseButton(dialog, primary.Text, primary.Choice, isDefault: primaryIsDefault));
        if (secondary is { } alternative)
            actions.Children.Add(CloseButton(dialog, alternative.Text, alternative.Choice));
        actions.Children.Add(CloseButton(dialog, Get("Cancel"), DocumentChoice.Cancel, isCancel: true));
        dialog.Content = Layout(new TextBlock { Text = prompt, TextWrapping = TextWrapping.Wrap }, actions);
        return dialog.ShowDialog<DocumentChoice>(owner);
    }

    internal static Task<string?> TextAsync(Window owner, string title, string label, string value)
    {
        var dialog = Create(title);
        var input = new TextBox { Text = value, MaxLength = 31 };
        AutomationProperties.SetName(input, label);
        var ok = new Button { Content = "OK", IsDefault = true };
        ok.Click += (_, _) => dialog.Close(input.Text?.Trim() ?? "");
        var actions = ButtonBar();
        actions.Children.Add(ok);
        actions.Children.Add(CloseButton<string?>(dialog, Get("Cancel"), null, isCancel: true));
        var fields = new StackPanel { Spacing = 6, Children = { new TextBlock { Text = label }, input } };
        dialog.Content = Layout(fields, actions);
        dialog.Opened += (_, _) =>
        {
            input.Focus();
            input.SelectAll();
        };
        return dialog.ShowDialog<string?>(owner);
    }

    internal static Task<CellFormatOptions?> EditFormatAsync(Window owner, string address, CellFormatOptions current, bool allowLockChanges)
    {
        var dialog = Create($"{Get("FormatCells")} · {address}");
        var numberFormat = new TextBox { Name = "CellNumberFormat", Text = current.NumberFormat, MaxLength = 255 };
        var numberLabel = Get("NumberFormatCode");
        AutomationProperties.SetName(numberFormat, numberLabel);
        var bold = Option("FormatBold", current.Bold);
        var italic = Option("FormatItalic", current.Italic);
        var wrap = Option("FormatWrap", current.WrapText);
        var locked = Option("FormatLocked", current.Locked);
        locked.IsEnabled = allowLockChanges;
        var fields = new StackPanel
        {
            Spacing = 6,
            Children = { new TextBlock { Text = numberLabel }, numberFormat, bold, italic, wrap, locked },
        };
        return EditAsync(owner, dialog, fields, () => new CellFormatOptions(
            string.IsNullOrWhiteSpace(numberFormat.Text) ? "General" : numberFormat.Text,
            bold.IsChecked == true, italic.IsChecked == true, wrap.IsChecked == true, locked.IsChecked == true));
    }

    internal static Task<ExcelCellFormatting?> EditRangeFormatAsync(Window owner)
    {
        var dialog = Create(Get("FormatSelectionTitle"));
        var numberFormat = new TextBox { Name = "CellNumberFormat", MaxLength = 255 };
        var label = Get("NumberFormatCode");
        AutomationProperties.SetName(numberFormat, label);
        var bold = FormatPatchOption("FormatBold");
        var italic = FormatPatchOption("FormatItalic");
        var wrap = FormatPatchOption("FormatWrap");
        var fields = new StackPanel
        {
            Spacing = 6,
            Children =
            {
                new TextBlock { Text = Get("FormatSelectionInstructions"), TextWrapping = TextWrapping.Wrap },
                new TextBlock { Text = label },
                numberFormat, bold, italic, wrap,
            },
        };
        return EditAsync(owner, dialog, fields, () => new ExcelCellFormatting
        {
            NumberFormat = string.IsNullOrWhiteSpace(numberFormat.Text) ? null : numberFormat.Text,
            Bold = bold.IsChecked,
            Italic = italic.IsChecked,
            WrapText = wrap.IsChecked,
        });
    }

    internal static Task<WorksheetProtectionOptions?> EditProtectionAsync(Window owner, string sheet, WorksheetProtectionOptions current)
    {
        var dialog = Create($"{Get("WorksheetProtection")} · {sheet}");
        var protection = Option("ProtectWorksheet", current.Protected);
        var selectLocked = Option("SelectLockedCells", current.SelectLocked);
        var selectUnlocked = Option("SelectUnlockedCells", current.SelectUnlocked);
        selectLocked.IsEnabled = selectUnlocked.IsEnabled = current.Protected;
        protection.IsCheckedChanged += (_, _) => selectLocked.IsEnabled = selectUnlocked.IsEnabled = protection.IsChecked == true;
        var fields = new StackPanel { Spacing = 6, Children = { protection, selectLocked, selectUnlocked } };
        return EditAsync(owner, dialog, fields, () => new WorksheetProtectionOptions(
            protection.IsChecked == true, selectLocked.IsChecked == true, selectUnlocked.IsChecked == true));
    }

    internal static Task<WorksheetTabColorChoice?> EditTabColorAsync(Window owner, string sheet, DrawingColor? current)
    {
        var dialog = Create($"{Get("TabColorTitle")} · {sheet}");
        var input = new TextBox
        {
            Name = "WorksheetTabColorHex",
            Text = current is { } color ? $"#{color.R:X2}{color.G:X2}{color.B:X2}" : "",
            PlaceholderText = "#RRGGBB",
            MaxLength = 7,
            Width = 120,
        };
        var colorLabel = Get("TabColorHex");
        AutomationProperties.SetName(input, colorLabel);
        var palette = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 5 };
        foreach (var (name, hex) in TabColorPalette)
        {
            var swatch = new Button
            {
                Name = name,
                Width = 37,
                Height = 32,
                Padding = new Thickness(5),
                HorizontalContentAlignment = HorizontalAlignment.Center,
                Content = ColorChip(new SolidColorBrush(Color.Parse(hex))),
            };
            AutomationProperties.SetName(swatch, Get(name));
            ToolTip.SetTip(swatch, $"{Get(name)} · {hex}");
            swatch.Click += (_, _) => input.Text = hex;
            palette.Children.Add(swatch);
        }

        var sample = ColorChip(null);
        var customColor = new StackPanel
        {
            Orientation = Orientation.Horizontal, Spacing = 10,
            Children = { new TextBlock { Text = colorLabel, VerticalAlignment = VerticalAlignment.Center }, input, sample },
        };
        var apply = new Button { Name = "ApplyWorksheetTabColor", Content = Get("ApplyTabColor"), IsDefault = true };
        apply.Click += (_, _) =>
        {
            if (ParseTabColor(input.Text) is { } edited) dialog.Close(new WorksheetTabColorChoice(edited));
        };
        void UpdateSample()
        {
            var selected = ParseTabColor(input.Text);
            apply.IsEnabled = selected.HasValue;
            sample.Background = selected is { } rgb ? new SolidColorBrush(Color.FromRgb(rgb.R, rgb.G, rgb.B)) : null;
        }
        input.TextChanged += (_, _) => UpdateSample();
        UpdateSample();

        var actions = ButtonBar();
        actions.Children.Add(CloseButton<WorksheetTabColorChoice?>(dialog, Get("RemoveTabColor"), new(null)));
        actions.Children.Add(apply);
        actions.Children.Add(CloseButton<WorksheetTabColorChoice?>(dialog, Get("Cancel"), null, isCancel: true));
        var fields = new StackPanel { Spacing = 12, Children = { palette, customColor } };
        dialog.Content = Layout(fields, actions);
        return dialog.ShowDialog<WorksheetTabColorChoice?>(owner);
    }

    private static DrawingColor? ParseTabColor(string? input)
    {
        var hex = (input ?? "").Trim().AsSpan();
        if (hex.Length == 7 && hex[0] == '#') hex = hex[1..];
        return hex.Length == 6 && uint.TryParse(hex, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var value)
            ? DrawingColor.FromArgb(unchecked((int)(0xFF000000U | value)))
            : null;
    }

    private static Border ColorChip(IBrush? color) => new()
    {
        Width = 23,
        Height = 19,
        VerticalAlignment = VerticalAlignment.Center,
        CornerRadius = new CornerRadius(3),
        BorderThickness = new Thickness(1),
        BorderBrush = new SolidColorBrush(Color.FromArgb(86, 108, 126, 150)),
        Background = color,
    };

    private static CheckBox Option(string key, bool value) => new() { Name = key, Content = Get(key), IsChecked = value };

    private static CheckBox FormatPatchOption(string key) =>
        new() { Name = key, Content = Get(key), IsThreeState = true, IsChecked = null };

    private static Task<T?> EditAsync<T>(Window owner, Window dialog, Control fields, Func<T> getValue) where T : class
    {
        var ok = new Button { Content = "OK", IsDefault = true };
        ok.Click += (_, _) => dialog.Close(getValue());
        var actions = ButtonBar();
        actions.Children.Add(ok);
        actions.Children.Add(CloseButton<T?>(dialog, Get("Cancel"), null, isCancel: true));
        dialog.Content = Layout(fields, actions);
        return dialog.ShowDialog<T?>(owner);
    }

    private static Window Create(string title) => new()
    {
        Title = title,
        Width = 430,
        SizeToContent = SizeToContent.Height,
        CanResize = false,
        WindowStartupLocation = WindowStartupLocation.CenterOwner,
        ShowInTaskbar = false,
    };

    private static StackPanel Layout(Control body, Control actions) =>
        new() { Margin = new Thickness(18), Spacing = 16, Children = { body, actions } };

    private static StackPanel ButtonBar() =>
        new() { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Spacing = 8 };

    private static Button CloseButton<T>(Window dialog, string text, T result, bool isDefault = false, bool isCancel = false)
    {
        var button = new Button { Content = text, IsDefault = isDefault, IsCancel = isCancel };
        button.Click += (_, _) => dialog.Close(result);
        return button;
    }
}
