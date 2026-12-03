using System.Diagnostics;
using System.Runtime.Versioning;
using System.Text;
using System.Xml.Linq;

namespace CompuMaster.Excel.Avalonia;

/// <summary>Installs custom workbook file types and sets their handlers for the current Linux desktop user.</summary>
[SupportedOSPlatform("linux")]
public static class LinuxWorkbookFileAssociations
{
    /// <summary>Registers a desktop launcher and selects it for the supplied custom extensions.</summary>
    /// <param name="executablePath">The path to the executable that accepts an absolute document path.</param>
    /// <param name="applicationDisplayName">The user-facing application name.</param>
    /// <param name="applicationId">A stable reverse-DNS identifier for the application's desktop launcher.</param>
    /// <param name="extensions">The custom file extensions, including their leading dots.</param>
    /// <returns>A task that completes after the desktop reports the application's launcher as the default.</returns>
    /// <remarks>Call after the user requests installation. Requires a desktop session and the xdg-mime utility.</remarks>
    public static async Task RegisterForCurrentUserAsync(string executablePath, string applicationDisplayName,
        string applicationId, IEnumerable<string> extensions)
    {
        if (!OperatingSystem.IsLinux())
            throw new PlatformNotSupportedException("Linux desktop file associations require Linux.");
        ArgumentException.ThrowIfNullOrWhiteSpace(executablePath);
        var executable = Path.GetFullPath(executablePath);
        var registration = LinuxWorkbookAssociationRegistration.Create(executable, applicationDisplayName, applicationId, extensions);
        if (!File.Exists(executable))
            throw new FileNotFoundException("The workbook application executable was not found.", executable);

        var dataHome = GetXdgHome("XDG_DATA_HOME", ".local/share");
        var configHome = GetXdgHome("XDG_CONFIG_HOME", ".config");
        await registration.RegisterAsync(dataHome, arguments => RunMimeCommandAsync(dataHome, configHome, arguments));
    }

    private static string GetXdgHome(string variableName, string defaultRelativePath)
    {
        var configured = Environment.GetEnvironmentVariable(variableName);
        if (configured is not null && Path.IsPathFullyQualified(configured))
            return configured;

        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        return Path.IsPathFullyQualified(home)
            ? Path.Combine(home, defaultRelativePath)
            : throw new InvalidOperationException($"No absolute per-user directory is available for {variableName}.");
    }

    private static async Task<string> RunMimeCommandAsync(string dataHome, string configHome, string[] arguments)
    {
        var startInfo = new ProcessStartInfo("xdg-mime")
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        startInfo.Environment["XDG_DATA_HOME"] = dataHome;
        startInfo.Environment["XDG_CONFIG_HOME"] = configHome;
        startInfo.Environment["XDG_UTILS_INSTALL_MODE"] = "user";
        foreach (var argument in arguments) startInfo.ArgumentList.Add(argument);
        using var process = Process.Start(startInfo) ?? throw new InvalidOperationException("Could not start xdg-mime.");
        var output = process.StandardOutput.ReadToEndAsync();
        var errors = process.StandardError.ReadToEndAsync();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
        try
        {
            await process.WaitForExitAsync(timeout.Token);
        }
        catch (OperationCanceledException)
        {
            if (!process.HasExited) process.Kill(entireProcessTree: true);
            throw new TimeoutException("xdg-mime did not finish in time.");
        }
        if (process.ExitCode != 0)
            throw new InvalidOperationException($"xdg-mime {arguments[0]} failed: {(await errors).Trim()}");
        return await output;
    }
}

internal sealed class LinuxWorkbookAssociationRegistration(string desktopId, string desktopEntry, string[] mimeTypes, XElement mimePackage)
{
    private const string MimePrefix = "application/";

    internal static LinuxWorkbookAssociationRegistration Create(string executablePath, string applicationDisplayName,
        string applicationId, IEnumerable<string> extensions)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(executablePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(applicationDisplayName);
        ArgumentException.ThrowIfNullOrWhiteSpace(applicationId);
        ArgumentNullException.ThrowIfNull(extensions);
        if (!executablePath.StartsWith('/') || executablePath.Contains('=') || executablePath.Any(char.IsControl))
            throw new ArgumentException("Use an absolute executable path without equals signs or control characters.", nameof(executablePath));
        if (applicationDisplayName.Any(char.IsControl))
            throw new ArgumentException("The application name contains a control character.", nameof(applicationDisplayName));
        if (applicationId.Length > 120 || !applicationId.Contains('.') || applicationId.Split('.').Any(part =>
            part.Length == 0 || char.IsAsciiDigit(part[0]) ||
            !part.All(character => char.IsAsciiLetterOrDigit(character) || character is '-' or '_')))
            throw new ArgumentException("Use a reverse-DNS application identifier.", nameof(applicationId));

        var suffixes = extensions.Select(ValidateExtension).Distinct(StringComparer.Ordinal).ToArray();
        if (suffixes.Length == 0)
            throw new ArgumentException("At least one extension is required.", nameof(extensions));
        var registeredTypes = suffixes.Select(extension => $"{MimePrefix}x-{applicationId.ToLowerInvariant()}-{extension[1..]}").ToArray();
        if (registeredTypes.Any(type => type.Length - MimePrefix.Length > 127))
            throw new ArgumentException("The application ID and extensions must fit into a MIME subtype.", nameof(extensions));

        var ns = (XNamespace)"http://www.freedesktop.org/standards/shared-mime-info";
        var mimeInfo = new XElement(ns + "mime-info", registeredTypes.Zip(suffixes, (type, extension) =>
            new XElement(ns + "mime-type", new XAttribute("type", type),
                new XElement(ns + "comment", $"{applicationDisplayName.Trim()} ({extension})"),
                new XElement(ns + "sub-class-of", new XAttribute("type", "application/zip")),
                new XElement(ns + "glob", new XAttribute("pattern", "*" + extension), new XAttribute("weight", 100)))));
        var entry = string.Join('\n', "[Desktop Entry]", "Type=Application",
            $"Name={EscapeDesktopValue(applicationDisplayName.Trim())}", $"Exec={DesktopExecutable(executablePath)} %f",
            "Terminal=false", $"MimeType={string.Join(';', registeredTypes)};", "");
        return new LinuxWorkbookAssociationRegistration(applicationId + ".desktop", entry, registeredTypes, mimeInfo);
    }

    internal async Task RegisterAsync(string dataHome, Func<string[], Task<string>> runMime)
    {
        var desktopDirectory = Path.Combine(dataHome, "applications");
        Directory.CreateDirectory(desktopDirectory);
        await File.WriteAllTextAsync(Path.Combine(desktopDirectory, desktopId), desktopEntry);

        var staging = Directory.CreateTempSubdirectory("workbook-mime-");
        var mimeFile = Path.Combine(staging.FullName, Path.ChangeExtension(desktopId, ".xml"));
        try
        {
            await File.WriteAllTextAsync(mimeFile, mimePackage.ToString());
            await runMime(["install", "--mode", "user", "--novendor", mimeFile]);
        }
        finally
        {
            File.Delete(mimeFile);
            staging.Delete();
        }
        await runMime(["default", desktopId, .. mimeTypes]);
        foreach (var mimeType in mimeTypes)
        {
            var actual = await runMime(["query", "default", mimeType]);
            if (!string.Equals(actual.Trim(), desktopId, StringComparison.Ordinal))
                throw new InvalidOperationException($"The desktop did not select '{desktopId}' for '{mimeType}'.");
        }
    }

    private static string ValidateExtension(string extension)
    {
        if (extension is null || extension.Length is < 2 or > 32 || extension[0] != '.' ||
            !char.IsAsciiLetterOrDigit(extension[1]) ||
            extension.Skip(1).Any(character => !char.IsAsciiLetterOrDigit(character) && character is not ('-' or '_')))
            throw new ArgumentException("Each extension must start with a dot and contain ASCII letters, numbers, hyphens or underscores.", "extensions");
        return extension.ToLowerInvariant();
    }

    private static string EscapeDesktopValue(string value) => value.Replace("\\", "\\\\", StringComparison.Ordinal);

    private static string DesktopExecutable(string executable)
    {
        var quoted = new StringBuilder("\"");
        foreach (var character in executable)
        {
            if (character is '\\' or '"' or '`' or '$') quoted.Append('\\');
            if (character == '%') quoted.Append('%');
            quoted.Append(character);
        }
        return EscapeDesktopValue(quoted.Append('"').ToString());
    }
}
