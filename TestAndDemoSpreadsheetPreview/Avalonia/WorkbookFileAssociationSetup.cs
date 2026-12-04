using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using static SpreadsheetPreviewSample.DemoText;

namespace SpreadsheetPreviewSample;

internal static class WorkbookFileAssociationSetup
{
    private const string ApplicationId = "com.compumaster.xlsx";

    internal static async Task RegisterAsync()
    {
        var executable = Environment.ProcessPath ?? throw new InvalidOperationException(Get("FileAssociationInstallRequired"));
        var extensions = OpenXmlWorkbookFileFormats.CompuMaster.Extensions.Keys;
        var assets = Path.Combine(AppContext.BaseDirectory, "Assets");
        if (OperatingSystem.IsWindows())
        {
            WindowsWorkbookFileAssociations.RegisterForCurrentUser(executable, WorkbookWindows.ApplicationName, ApplicationId,
                extensions, setDefaultForUnclaimedExtensions: true, Path.Combine(assets, "Workbook.ico"));
            WindowsWorkbookFileAssociations.OpenDefaultAppsSettings();
        }
        else if (OperatingSystem.IsLinux())
        {
            await LinuxWorkbookFileAssociations.RegisterForCurrentUserAsync(executable, WorkbookWindows.ApplicationName,
                ApplicationId, extensions, Path.Combine(assets, "CompuMasterXlsx.png"), Path.Combine(assets, "Workbook.png"));
        }
        else if (OperatingSystem.IsMacOS())
        {
            var binaries = Path.GetDirectoryName(executable)!;
            var bundle = Directory.GetParent(binaries)?.Parent;
            if (bundle is null || !bundle.Name.EndsWith(".app", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException(Get("FileAssociationInstallRequired"));
            try
            {
                await MacWorkbookFileAssociations.RegisterForCurrentUserAsync(bundle.FullName,
                    extensions.Select(extension => ApplicationId + extension));
            }
            catch (FileNotFoundException ex)
            {
                throw new InvalidOperationException(Get("FileAssociationInstallRequired"), ex);
            }
        }
        else
        {
            throw new PlatformNotSupportedException(Get("FileAssociationPlatformNotSupported"));
        }
    }
}
