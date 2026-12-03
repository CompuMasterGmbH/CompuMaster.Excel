using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Platform.Storage;
using Avalonia.Themes.Fluent;
using Avalonia.Threading;
using CompuMaster.Excel.ExcelOps;

namespace SpreadsheetPreviewSample;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        if (args is ["--smoke"])
            return CheckWorkbookRoundTrip();
        if (args is ["--register-file-types"])
        {
            try
            {
                WorkbookFileAssociationSetup.RegisterAsync().GetAwaiter().GetResult();
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.Message);
                return 1;
            }
        }

        return AppBuilder.Configure<SpreadsheetDemoApplication>()
            .UsePlatformDetect()
            .StartWithClassicDesktopLifetime(args);
    }

    private static int CheckWorkbookRoundTrip()
    {
        var path = Path.Combine(Path.GetTempPath(), $"compumaster-xlsx-{Guid.NewGuid():N}.cmxlsx");
        try
        {
            using (var document = DemoWorkbook.Create())
            {
                document.SetCellInput("Sheet1", "A1", "6");
                document.SetCellInput("Sheet1", "B1", "=A1*7");
                document.Recalculate();
                document.Save(path);
            }

            using var reopened = DemoWorkbook.Open(path);
            var result = reopened.Workbook.LookupCellValue<int>("Sheet1", 0, 1, FormulaCalculationMode.UseCachedValueOnly);
            return reopened.GetCellInput("Sheet1", "B1") == "=A1*7" && result == 42 ? 0 : 1;
        }
        finally
        {
            File.Delete(path);
        }
    }
}

internal sealed class SpreadsheetDemoApplication : Application
{
    public override void Initialize() => Styles.Add(new FluentTheme());

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            Name = WorkbookWindows.ApplicationName;
            desktop.ShutdownMode = ShutdownMode.OnLastWindowClose;
            var windows = new WorkbookWindows();
            var initial = new WorkbookWindow(windows, DemoWorkbook.Create(windows.FileFormats));
            desktop.MainWindow = initial;
            initial.Opened += (_, _) =>
            {
                foreach (var path in desktop.Args ?? [])
                    initial.EnqueueActivatedFile(path);
            };
            if (this.TryGetFeature<IActivatableLifetime>() is { } activation)
            {
                activation.Activated += (_, e) =>
                {
                    if (e is not FileActivatedEventArgs files) return;
                    var paths = files.Files.Select(file => file.TryGetLocalPath()).OfType<string>().ToArray();
                    Dispatcher.UIThread.Post(() =>
                    {
                        var target = windows.ActiveWindow ?? initial;
                        foreach (var path in paths) target.EnqueueActivatedFile(path);
                    });
                };
            }
        }
        base.OnFrameworkInitializationCompleted();
    }
}
