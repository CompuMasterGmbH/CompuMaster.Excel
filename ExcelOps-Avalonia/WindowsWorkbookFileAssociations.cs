using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;

[assembly: InternalsVisibleTo("CompuMaster.Excel.Avalonia.Test")]

namespace CompuMaster.Excel.Avalonia;

/// <summary>Registers workbook file associations for the current Windows user.</summary>
[SupportedOSPlatform("windows")]
public static class WindowsWorkbookFileAssociations
{
    private const uint AssociationChanged = 0x08000000;

    /// <summary>Registers the supplied application in Open With and Windows Default Apps.</summary>
    /// <param name="executablePath">The full path to the installed application executable.</param>
    /// <param name="applicationDisplayName">The friendly application name shown in Windows.</param>
    /// <param name="applicationId">A stable, unique application identifier consisting of ASCII letters, digits, periods, hyphens or underscores.</param>
    /// <param name="extensions">The supported file extensions, with or without a leading period.</param>
    /// <param name="setDefaultForUnclaimedExtensions">Whether to set the fallback association for extensions with no existing Windows default or current user choice.</param>
    /// <remarks>Windows keeps existing defaults and user choices. The executable receives the selected file path as its first argument.
    /// Call this method from an explicit setup action after the executable is installed.</remarks>
    /// <exception cref="PlatformNotSupportedException">The application is running outside Windows.</exception>
    /// <exception cref="ArgumentException">An argument is empty, unsupported or contains invalid characters.</exception>
    /// <exception cref="FileNotFoundException">The executable does not exist.</exception>
    /// <exception cref="InvalidOperationException">The display name is already registered for another application.</exception>
    public static void RegisterForCurrentUser(string executablePath, string applicationDisplayName, string applicationId,
        IEnumerable<string> extensions, bool setDefaultForUnclaimedExtensions = false) =>
        RegisterForCurrentUser(executablePath, applicationDisplayName, applicationId, extensions,
            setDefaultForUnclaimedExtensions, documentIconPath: null);

    /// <inheritdoc cref="RegisterForCurrentUser(string, string, string, IEnumerable{string}, bool)"/>
    /// <param name="documentIconPath">The full path to an installed icon file (.ico, .exe, or .dll) for associated documents,
    /// or <see langword="null"/> to use the application executable's icon. The application icon is unchanged.</param>
    /// <exception cref="FileNotFoundException">The executable or the supplied icon file does not exist.</exception>
    public static void RegisterForCurrentUser(string executablePath, string applicationDisplayName, string applicationId,
        IEnumerable<string> extensions, bool setDefaultForUnclaimedExtensions, string? documentIconPath)
    {
        EnsureWindows();
        var registration = WorkbookFileAssociationRegistration.Create(executablePath, applicationDisplayName, applicationId,
            extensions, documentIconPath);
        if (!File.Exists(executablePath))
            throw new FileNotFoundException("The workbook application executable does not exist.", executablePath);
        if (documentIconPath is not null && !File.Exists(documentIconPath))
            throw new FileNotFoundException("The workbook document icon does not exist.", documentIconPath);

        using var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Default);
        using var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Default);
        registration.Apply(setDefaultForUnclaimedExtensions,
            (key, name) => ReadValue(user, key, name),
            key => ReadValue(machine, key, string.Empty),
            key =>
            {
                using var existing = user.OpenSubKey(key);
                return existing is not null;
            },
            (key, name, value) =>
            {
                using var destination = user.CreateSubKey(key);
                destination.SetValue(name, value, RegistryValueKind.String);
            });
        SHChangeNotify(AssociationChanged, 0, IntPtr.Zero, IntPtr.Zero);
    }

    /// <summary>Opens the Windows Default Apps settings so the user can choose existing associations.</summary>
    /// <exception cref="PlatformNotSupportedException">The application is running outside Windows.</exception>
    public static void OpenDefaultAppsSettings()
    {
        EnsureWindows();
        using var settings = Process.Start(new ProcessStartInfo("ms-settings:defaultapps") { UseShellExecute = true });
    }

    private static object? ReadValue(RegistryKey root, string key, string name)
    {
        using var source = root.OpenSubKey(key);
        return source?.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
    }

    private static void EnsureWindows()
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException("Windows file associations require Windows.");
    }

    [DllImport("shell32.dll", ExactSpelling = true)]
    private static extern void SHChangeNotify(uint eventId, uint flags, IntPtr item1, IntPtr item2);
}

internal sealed class WorkbookFileAssociationRegistration
{
    private const string ClassesKey = @"Software\Classes";
    private const string RegisteredApplicationsKey = @"Software\RegisteredApplications";
    private const string ExplorerExtensionsKey = @"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts";

    private readonly string _executablePath;
    private readonly string _documentIconPath;
    private readonly string _displayName;
    private readonly string _capabilitiesKey;
    private readonly string _progId;
    private readonly string[] _extensions;

    private WorkbookFileAssociationRegistration(string executablePath, string displayName, string applicationId, string[] extensions,
        string? documentIconPath)
    {
        _executablePath = executablePath;
        _documentIconPath = documentIconPath ?? executablePath;
        _displayName = displayName;
        _capabilitiesKey = $@"Software\CompuMaster\Excel\WorkbookAssociations\{applicationId}\Capabilities";
        // An application-specific ProgID also keeps arbitrary application IDs out of Classes.
        var hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(applicationId)));
        _progId = $"CMWorkbook.File.{hash[..20]}";
        _extensions = extensions;
    }

    internal static WorkbookFileAssociationRegistration Create(string executablePath, string applicationDisplayName,
        string applicationId, IEnumerable<string> extensions, string? documentIconPath = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(executablePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(applicationDisplayName);
        ArgumentException.ThrowIfNullOrWhiteSpace(applicationId);
        ArgumentNullException.ThrowIfNull(extensions);

        if (!Path.IsPathFullyQualified(executablePath) || executablePath.Any(char.IsControl) ||
            executablePath.Contains('"') || executablePath.Contains('%') ||
            !string.Equals(Path.GetExtension(executablePath), ".exe", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Expected a fully qualified .exe path without quotes or percent signs.", nameof(executablePath));

        if (documentIconPath is not null &&
            (!Path.IsPathFullyQualified(documentIconPath) || documentIconPath.Any(char.IsControl) ||
             documentIconPath.Contains('"') || documentIconPath.Contains('%') ||
             Path.GetExtension(documentIconPath).ToLowerInvariant() is not (".ico" or ".exe" or ".dll")))
            throw new ArgumentException("Expected a fully qualified .ico, .exe, or .dll path without quotes or percent signs.",
                nameof(documentIconPath));

        if (applicationDisplayName.Any(char.IsControl) || applicationDisplayName.StartsWith('@'))
            throw new ArgumentException("Expected a plain application display name.", nameof(applicationDisplayName));

        if (applicationId.Length > 255 || !char.IsAsciiLetterOrDigit(applicationId[0]) ||
            !applicationId.All(character => char.IsAsciiLetterOrDigit(character) || character is '.' or '-' or '_'))
            throw new ArgumentException("Expected an application ID starting with an ASCII letter or digit and containing only ASCII letters, digits, periods, hyphens or underscores.", nameof(applicationId));

        var names = extensions.Select(NormalizeExtension).Distinct(StringComparer.Ordinal).ToArray();
        if (names.Length == 0)
            throw new ArgumentException("Specify at least one workbook extension.", nameof(extensions));

        return new WorkbookFileAssociationRegistration(Path.GetFullPath(executablePath), applicationDisplayName,
            applicationId.ToLowerInvariant(), names, documentIconPath is null ? null : Path.GetFullPath(documentIconPath));
    }

    private static string NormalizeExtension(string extension)
    {
        var token = extension?.Trim() ?? string.Empty;
        if (token.StartsWith('.')) token = token[1..];
        if (token.Length is 0 or > 254 || !char.IsAsciiLetterOrDigit(token[0]) ||
            !token.All(character => char.IsAsciiLetterOrDigit(character) || character is '-' or '_'))
            throw new ArgumentException("Expected an extension consisting of ASCII letters, digits, hyphens or underscores.", "extensions");
        return "." + token.ToLowerInvariant();
    }

    internal void Apply(bool setDefaultForUnclaimedExtensions, Func<string, string, object?> readUserValue,
        Func<string, object?> readMachineDefault, Func<string, bool> userKeyExists, Action<string, string, string> writeUserValue)
    {
        var priorRegistration = readUserValue(RegisteredApplicationsKey, _displayName);
        if (priorRegistration is not null && !string.Equals(priorRegistration as string, _capabilitiesKey, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("The application display name is already registered by another application.");

        var classKey = $@"{ClassesKey}\{_progId}";
        writeUserValue(classKey, string.Empty, _displayName);
        writeUserValue($@"{classKey}\DefaultIcon", string.Empty, $"\"{_documentIconPath}\",0");
        writeUserValue($@"{classKey}\shell\open\command", string.Empty, $"\"{_executablePath}\" \"%1\"");
        writeUserValue(_capabilitiesKey, "ApplicationName", _displayName);
        writeUserValue(_capabilitiesKey, "ApplicationDescription", _displayName);
        writeUserValue(_capabilitiesKey, "ApplicationIcon", $"\"{_executablePath}\",0");
        foreach (var extension in _extensions)
        {
            writeUserValue($@"{_capabilitiesKey}\FileAssociations", extension, _progId);
            writeUserValue($@"{ClassesKey}\{extension}\OpenWithProgids", _progId, string.Empty);
        }
        writeUserValue(RegisteredApplicationsKey, _displayName, _capabilitiesKey);

        if (!setDefaultForUnclaimedExtensions)
            return;

        foreach (var extension in _extensions)
        {
            var classExtensionKey = $@"{ClassesKey}\{extension}";
            if (IsUnclaimed(readUserValue(classExtensionKey, string.Empty)) &&
                IsUnclaimed(readMachineDefault(classExtensionKey)) &&
                !userKeyExists($@"{ExplorerExtensionsKey}\{extension}\UserChoice"))
                writeUserValue(classExtensionKey, string.Empty, _progId);
        }
    }

    private static bool IsUnclaimed(object? value) => value is null or "";
}
