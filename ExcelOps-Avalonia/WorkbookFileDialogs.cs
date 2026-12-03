using Avalonia.Platform.Storage;
using CompuMaster.Excel.ExcelOps;

namespace CompuMaster.Excel.Avalonia;

/// <summary>Creates Avalonia file picker options from an Open XML workbook format profile.</summary>
public static class WorkbookFileDialogs
{
    /// <summary>Creates options to open files with extensions enabled in a workbook format profile.</summary>
    /// <param name="formats">The enabled workbook formats.</param>
    /// <param name="title">The localized title of the file picker.</param>
    /// <param name="fileTypeName">The localized name shown for workbook files.</param>
    /// <param name="allowMultiple">Whether the picker allows more than one file.</param>
    /// <returns>Open options with a default filter that includes every enabled extension.</returns>
    public static FilePickerOpenOptions CreateOpenOptions(OpenXmlWorkbookFileFormats formats, string title,
        string fileTypeName, bool allowMultiple = false)
    {
        ArgumentNullException.ThrowIfNull(title);
        ArgumentNullException.ThrowIfNull(fileTypeName);
        var extensions = GetExtensions(formats, kind: null, preferredExtension: null);
        var choices = extensions.Select(extension => ExtensionChoice(fileTypeName, extension)).ToList();
        if (extensions.Length > 1)
        {
            choices.Insert(0, new FilePickerFileType(fileTypeName)
            {
                Patterns = extensions.Select(extension => "*" + extension).ToArray(),
            });
        }

        return new FilePickerOpenOptions
        {
            Title = title,
            AllowMultiple = allowMultiple,
            FileTypeFilter = choices.AsReadOnly(),
            SuggestedFileType = choices[0],
        };
    }

    /// <summary>Creates options to save a workbook with an extension enabled in the format profile.</summary>
    /// <param name="formats">The enabled workbook formats.</param>
    /// <param name="title">The localized title of the file picker.</param>
    /// <param name="fileTypeName">The localized name shown for workbook files.</param>
    /// <param name="suggestedFileName">The name to suggest in the native picker.</param>
    /// <param name="preferredExtension">The extension to suggest, with or without a leading dot.</param>
    /// <param name="kind">The workbook content kind to keep when choosing a save extension.</param>
    /// <returns>Save options with one choice per compatible extension and the selected default listed first.</returns>
    /// <remarks>An unavailable preferred extension falls back to the profile default or the first compatible extension.
    /// The caller validates the actual extension returned by the storage provider before saving.</remarks>
    /// <exception cref="ArgumentException">The profile has no extension for <paramref name="kind"/>.</exception>
    public static FilePickerSaveOptions CreateSaveOptions(OpenXmlWorkbookFileFormats formats, string title,
        string fileTypeName, string? suggestedFileName = null, string? preferredExtension = null,
        OpenXmlWorkbookFileKind? kind = null)
    {
        ArgumentNullException.ThrowIfNull(title);
        ArgumentNullException.ThrowIfNull(fileTypeName);
        var extensions = GetExtensions(formats, kind, preferredExtension);
        var choices = extensions.Select(extension => ExtensionChoice(fileTypeName, extension)).ToArray();
        return new FilePickerSaveOptions
        {
            Title = title,
            SuggestedFileName = suggestedFileName,
            DefaultExtension = extensions[0][1..],
            SuggestedFileType = choices[0],
            FileTypeChoices = Array.AsReadOnly(choices),
            ShowOverwritePrompt = true,
        };
    }

    private static FilePickerFileType ExtensionChoice(string fileTypeName, string extension) =>
        new($"{fileTypeName} (*{extension})") { Patterns = ["*" + extension] };

    private static string[] GetExtensions(OpenXmlWorkbookFileFormats formats, OpenXmlWorkbookFileKind? kind,
        string? preferredExtension)
    {
        ArgumentNullException.ThrowIfNull(formats);
        var extensions = formats.Extensions.Where(entry => kind is null || entry.Value == kind).Select(entry => entry.Key).ToArray();
        if (extensions.Length == 0)
            throw new ArgumentException("The format profile has no extension for the requested workbook kind.", nameof(kind));

        var preferred = preferredExtension?.Trim();
        if (!string.IsNullOrEmpty(preferred) && !preferred.StartsWith('.'))
            preferred = "." + preferred;

        var selected = extensions.FirstOrDefault(extension => string.Equals(extension, preferred, StringComparison.OrdinalIgnoreCase))
            ?? extensions.FirstOrDefault(extension => string.Equals(extension, formats.DefaultExtension, StringComparison.OrdinalIgnoreCase))
            ?? extensions[0];
        return extensions.OrderByDescending(extension => string.Equals(extension, selected, StringComparison.OrdinalIgnoreCase)).ToArray();
    }
}
