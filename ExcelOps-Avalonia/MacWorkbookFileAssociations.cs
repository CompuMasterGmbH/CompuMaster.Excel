using System.Diagnostics;
using System.Runtime.Versioning;

namespace CompuMaster.Excel.Avalonia;

/// <summary>Sets the default application for declared workbook types for the current macOS user.</summary>
[SupportedOSPlatform("macos")]
public static class MacWorkbookFileAssociations
{
    /// <summary>Sets a macOS application as the default for the specified uniform type identifiers.</summary>
    /// <param name="applicationBundlePath">The absolute path to the installed application bundle.</param>
    /// <param name="contentTypeIdentifiers">The reverse-DNS uniform type identifiers declared by the application.</param>
    /// <returns>A task that completes after macOS confirms the application as the default for each requested type.</returns>
    /// <remarks>Call after the user requests installation. The host declares its file types in Info.plist and
    /// bundles the RegisterWorkbookFileTypes Swift executable in Contents/MacOS. macOS may ask the current user
    /// for consent. Requires macOS 12 or later.</remarks>
    /// <exception cref="PlatformNotSupportedException">The current platform does not meet the minimum macOS version.</exception>
    /// <exception cref="ArgumentNullException">An argument is null.</exception>
    /// <exception cref="ArgumentException">The bundle path or a content type identifier is invalid, or the list is empty.</exception>
    /// <exception cref="FileNotFoundException">The bundle is missing the registration helper.</exception>
    /// <exception cref="InvalidOperationException">The helper reports a failed or incomplete registration.</exception>
    public static async Task RegisterForCurrentUserAsync(string applicationBundlePath, IEnumerable<string> contentTypeIdentifiers)
    {
        if (!OperatingSystem.IsMacOSVersionAtLeast(12))
            throw new PlatformNotSupportedException("Workbook file associations require macOS 12 or later.");

        ArgumentException.ThrowIfNullOrWhiteSpace(applicationBundlePath);
        ArgumentNullException.ThrowIfNull(contentTypeIdentifiers);
        if (!Path.IsPathFullyQualified(applicationBundlePath))
            throw new ArgumentException("Expected an absolute path to a macOS application bundle.", nameof(applicationBundlePath));
        var bundle = Path.TrimEndingDirectorySeparator(Path.GetFullPath(applicationBundlePath));
        if (!string.Equals(Path.GetExtension(bundle), ".app", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Expected the path to a .app bundle.", nameof(applicationBundlePath));

        var identifiers = contentTypeIdentifiers.Distinct(StringComparer.Ordinal).ToArray();
        if (identifiers.Length == 0 || identifiers.Any(identifier =>
            string.IsNullOrEmpty(identifier) || !identifier.Contains('.') ||
            identifier.Split('.').Any(part => part.Length == 0 ||
                part.Any(character => !char.IsAsciiLetterOrDigit(character) && character != '-'))))
        {
            throw new ArgumentException("Supply at least one valid uniform type identifier.", nameof(contentTypeIdentifiers));
        }

        var helper = Path.Combine(bundle, "Contents", "MacOS", "RegisterWorkbookFileTypes");
        if (!File.Exists(helper))
            throw new FileNotFoundException("The application bundle is missing the workbook file registration helper.", helper);

        var startInfo = new ProcessStartInfo(helper)
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        startInfo.ArgumentList.Add(bundle);
        foreach (var identifier in identifiers)
            startInfo.ArgumentList.Add(identifier);

        using var process = Process.Start(startInfo)
            ?? throw new InvalidOperationException("Could not start the workbook file registration helper.");
        var output = process.StandardOutput.ReadToEndAsync();
        var errors = process.StandardError.ReadToEndAsync();
        await process.WaitForExitAsync().ConfigureAwait(false);
        var standardOutput = (await output.ConfigureAwait(false)).Trim();
        var standardError = (await errors.ConfigureAwait(false)).Trim();
        if (process.ExitCode != 0)
        {
            var message = $"Workbook file registration exited with code {process.ExitCode}.";
            var details = new[] { message, standardError, standardOutput }.Where(line => line.Length != 0);
            throw new InvalidOperationException(string.Join(Environment.NewLine, details));
        }
    }
}
