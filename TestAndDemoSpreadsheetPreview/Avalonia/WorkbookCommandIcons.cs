using Avalonia.Controls;
using Avalonia.Media;

namespace SpreadsheetPreviewSample;

internal enum WorkbookCommandIcon
{
    New,
    Open,
    Save,
    SaveAs,
    Recalculate,
    Copy,
    Paste,
    Clear,
    Format,
    Protect,
    ProtectWorkbook,
    AddWorksheet,
    WorksheetTabs,
}

internal static class WorkbookCommandIcons
{
    private const double Size = 16;
    private static readonly Pen Outline = new(Brushes.Black, 1.35, lineCap: PenLineCap.Round, lineJoin: PenLineJoin.Round);

    internal static PathIcon Create(WorkbookCommandIcon icon) => new()
    {
        Width = Size,
        Height = Size,
        Data = Geometry.Parse(OutlineFor(icon)).GetWidenedGeometry(Outline),
        IsHitTestVisible = false,
    };

    // The catalog stores original centerlines on a 16-by-16 coordinate grid.
    // Widening supplies the outline; the host foreground supplies its visible color.
    private static string OutlineFor(WorkbookCommandIcon icon) => icon switch
    {
        WorkbookCommandIcon.New =>
            "M3.3 13.9 V2.1 H8.9 L12.7 5.9 V8.2 M3.3 13.9 H8.2 M8.7 2.2 V6 H12.4 M12 9.5 V14.1 M9.7 11.8 H14.3",
        WorkbookCommandIcon.Open =>
            "M2.2 12.9 V4.5 Q2.2 3.7 3 3.7 H6.1 L7.6 5.3 H12.7 V7.9 M2.2 12.9 L4.6 7.9 H14.8 L12.6 12.9 Z",
        WorkbookCommandIcon.Save =>
            "M8 2.1 V10 M5.4 7.4 L8 10 L10.6 7.4 M2.6 10.7 V13.7 H13.4 V10.7",
        WorkbookCommandIcon.SaveAs =>
            "M2.6 10.7 V13.7 H13.4 V10.7 M4.3 8.9 H7.1 L11.6 4.4 M8.3 4.4 H11.6 V7.7",
        WorkbookCommandIcon.Recalculate =>
            "M3.7 5 C5.7 2 10.5 2 12.6 5.2 L13.1 6 M10.3 6 H13.1 V3.3 " +
            "M12.3 11 C10.3 14 5.5 14 3.4 10.8 L2.9 10 M5.7 10 H2.9 V12.7",
        WorkbookCommandIcon.Copy =>
            "M10.4 2.4 H2.7 V10.2 H4.2 M6.2 5.7 H13.3 V13.8 H6.2 Z M8.2 8.5 H11.3 M8.2 10.8 H11.3",
        WorkbookCommandIcon.Paste =>
            "M5.5 4 H3.2 V13.8 H12.8 V4 H10.5 M5.5 2.3 H10.5 V5.6 H5.5 Z M5.6 8.6 H10.4 M5.6 10.9 H10.4",
        WorkbookCommandIcon.Clear =>
            "M2.5 9.6 L9.5 2.6 L13.5 6.6 L6.5 13.6 H5.8 Z M5.4 6.7 L9.4 10.7 M6.5 13.6 H14",
        WorkbookCommandIcon.Format =>
            "M2.2 12.8 L5.3 3.2 L8.4 12.8 M3.4 9.2 H7.2 M10.5 4.8 H13.8 M10.5 7.9 H13.8 M10.5 11 H13.8",
        WorkbookCommandIcon.Protect =>
            "M8 2.1 L13.3 4.1 V7 C13.3 10.1 11.2 12.5 8 14.1 C4.8 12.5 2.7 10.1 2.7 7 V4.1 Z " +
            "M5.5 7.9 L7.2 9.6 L10.6 6.2",
        WorkbookCommandIcon.ProtectWorkbook =>
            "M2.2 13.5 V2.3 H12 V5 M2.2 13.5 H6.8 M4.7 2.3 V13.5 M6.8 5.2 H8.5 " +
            "M8.2 9.5 H14.1 V14 H8.2 Z M9.3 9.5 V8 Q9.3 6.4 11.15 6.4 Q13 6.4 13 8 V9.5 M11.15 11.2 V12.1",
        WorkbookCommandIcon.AddWorksheet =>
            "M2.2 12.9 V3.1 H13.4 V7 M2.2 12.9 H8.2 M2.2 6.7 H13.4 M6.5 6.7 V12.9 M11.9 8.8 V14 M9.3 11.4 H14.5",
        WorkbookCommandIcon.WorksheetTabs =>
            "M2.1 12.7 V5.6 H7.1 L8.6 7.6 H10.8 V12.7 Z M8.6 5.2 H12.4 L13.9 7.1 V12.7 H10.8",
        _ => throw new ArgumentOutOfRangeException(nameof(icon)),
    };
}
