using System.Resources;

namespace SpreadsheetPreviewSample;

internal static class DemoText
{
    private static readonly ResourceManager Resources = new(
        "SpreadsheetPreview.Avalonia.Demo.DemoStrings", typeof(DemoText).Assembly);

    internal static string Get(string key) => Resources.GetString(key) ?? key;
}
