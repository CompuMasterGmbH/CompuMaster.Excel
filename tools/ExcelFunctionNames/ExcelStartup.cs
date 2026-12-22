using System.Diagnostics;
using System.Globalization;
using Microsoft.Win32;

internal static class ExcelStartup
{
    internal static object Start(CultureInfo culture, bool switchLanguage)
    {
        if (Process.GetProcessesByName("EXCEL").Length != 0)
            throw new InvalidOperationException("Run the probe with Excel closed.");
        var excel = Type.GetTypeFromProgID("Excel.Application", true)!;
        if (!switchLanguage) return Activator.CreateInstance(excel)!;

        // Office shares this user setting across applications. Restore it as soon as
        // the new Excel process has read it, even on a failed activation.
        using var settings = Registry.CurrentUser.OpenSubKey(
            @"Software\Microsoft\Office\16.0\Common\LanguageResources", writable: true)
            ?? throw new InvalidOperationException("Office 16 language settings are unavailable.");
        const string order = "UIFallbackLanguages", language = "UILanguageTag";
        if (settings.GetValue(order) is not string originalOrder ||
            settings.GetValue(language) is not string originalTag ||
            settings.GetValueKind(order) != RegistryValueKind.String ||
            settings.GetValueKind(language) != RegistryValueKind.String)
            throw new InvalidOperationException("Unsupported Office language settings.");
        string tag = culture.Name.ToLowerInvariant();
        string[] installed = originalOrder.Split(';');
        if (tag.Length == 0 || !installed.Contains(tag, StringComparer.OrdinalIgnoreCase))
            throw new InvalidOperationException("Select an installed Office display language.");
        dynamic? app = null;
        try
        {
            try
            {
                settings.SetValue(order, string.Join(";", installed.Prepend(tag).Distinct(StringComparer.OrdinalIgnoreCase)));
                settings.SetValue(language, tag);
                app = Activator.CreateInstance(excel)!;
                int effective = app.LanguageSettings.LanguageID[2];
                if (effective != culture.LCID)
                    throw new InvalidOperationException($"Office selected UI {effective} instead of {culture.LCID}.");
            }
            finally
            {
                try { settings.SetValue(language, originalTag); }
                finally { settings.SetValue(order, originalOrder); }
                if (!originalOrder.Equals(settings.GetValue(order)) || !originalTag.Equals(settings.GetValue(language)))
                    throw new IOException("Verify Office display language settings before continuing.");
            }
            return app;
        }
        catch
        {
            if (app != null) app.Quit();
            throw;
        }
    }
}
