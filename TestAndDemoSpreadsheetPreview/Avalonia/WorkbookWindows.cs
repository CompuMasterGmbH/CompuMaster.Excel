using Avalonia.Controls;
using Avalonia.Threading;
using CompuMaster.Excel.Avalonia;
using CompuMaster.Excel.ExcelOps;
using static SpreadsheetPreviewSample.DemoText;

namespace SpreadsheetPreviewSample;

internal sealed class WorkbookWindows
{
    internal const string ApplicationName = "CompuMaster XLSX";
    private static readonly StringComparer FilePathComparer = OperatingSystem.IsWindows()
        ? StringComparer.OrdinalIgnoreCase
        : StringComparer.Ordinal;

    private readonly List<WorkbookWindow> _windows = [];
    private readonly HashSet<string> _saving = new(FilePathComparer);
    private bool _exiting;
    private long _openingVersion;

    internal WorkbookWindows(WorkbookCommandOptions? commandOptions = null, bool useCompactToolbar = false,
        OpenXmlWorkbookFileFormats? fileFormats = null)
    {
        CommandOptions = commandOptions ?? new WorkbookCommandOptions();
        UseCompactToolbar = useCompactToolbar;
        FileFormats = fileFormats ?? OpenXmlWorkbookFileFormats.OfficeAndCompuMaster;
        Windows = _windows.AsReadOnly();
    }

    internal event EventHandler? Changed;

    internal IReadOnlyList<WorkbookWindow> Windows { get; }
    internal WorkbookCommandOptions CommandOptions { get; }
    internal bool UseCompactToolbar { get; }
    internal OpenXmlWorkbookFileFormats FileFormats { get; }
    internal WorkbookWindow? ActiveWindow { get; private set; }

    internal void Register(WorkbookWindow window)
    {
        Dispatcher.UIThread.VerifyAccess();
        ArgumentNullException.ThrowIfNull(window);
        if (_windows.Contains(window))
            return;

        _windows.Add(window);
        _openingVersion++;
        ActiveWindow ??= window;
        NotifyChanged();
    }

    internal void Unregister(WorkbookWindow window)
    {
        Dispatcher.UIThread.VerifyAccess();
        if (!_windows.Remove(window))
            return;

        if (ActiveWindow == window)
            ActiveWindow = _windows.LastOrDefault();
        NotifyChanged();
    }

    internal void NotifyChanged()
    {
        Dispatcher.UIThread.VerifyAccess();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    internal void RecordActivation(WorkbookWindow window)
    {
        Dispatcher.UIThread.VerifyAccess();
        if (ActiveWindow == window || !_windows.Contains(window))
            return;

        ActiveWindow = window;
        NotifyChanged();
    }

    internal WorkbookWindow? FindOpenWorkbook(string path)
    {
        Dispatcher.UIThread.VerifyAccess();
        var fullPath = Path.GetFullPath(path);
        return _windows.Find(window => FilePathComparer.Equals(window.DocumentPath, fullPath));
    }

    internal bool IsSaving(string path) => _saving.Contains(Path.GetFullPath(path));

    internal void BeginSave(WorkbookWindow window, string path)
    {
        var fullPath = Path.GetFullPath(path);
        if (FindOpenWorkbook(fullPath) is { } owner && !ReferenceEquals(owner, window))
            throw new IOException(Get("FileOpenInAnotherWindow"));
        if (!_saving.Add(fullPath))
            throw new IOException(Get("FileSavingInAnotherWindow"));
    }

    internal void EndSave(string path) => _saving.Remove(Path.GetFullPath(path));

    internal void Show(DemoWorkbook document)
    {
        Dispatcher.UIThread.VerifyAccess();
        ArgumentNullException.ThrowIfNull(document);
        var window = new WorkbookWindow(this, document);
        window.Show();
        Activate(window);
    }

    internal bool ActivateRelative(WorkbookWindow current, int direction)
    {
        Dispatcher.UIThread.VerifyAccess();
        var index = _windows.IndexOf(current);
        if (index < 0 || direction == 0 || _windows.Count < 2)
            return false;

        var next = (index + Math.Sign(direction) + _windows.Count) % _windows.Count;
        Activate(_windows[next]);
        return true;
    }

    internal void Activate(WorkbookWindow window)
    {
        Dispatcher.UIThread.VerifyAccess();
        if (!_windows.Contains(window))
            return;

        if (window.WindowState == WindowState.Minimized)
            window.WindowState = WindowState.Normal;
        window.Activate();
        RecordActivation(window);
    }

    internal async Task ExitAsync()
    {
        Dispatcher.UIThread.VerifyAccess();
        if (_exiting)
            return;

        _exiting = true;
        try
        {
            var snapshot = _windows.ToArray();
            var openingVersion = _openingVersion;
            foreach (var window in snapshot)
            {
                if (!_windows.Contains(window))
                    continue;
                if (!await window.ConfirmApplicationExitAsync() || _openingVersion != openingVersion)
                    return;
            }

            foreach (var window in snapshot)
                if (_windows.Contains(window))
                    window.CloseApproved();
        }
        finally
        {
            _exiting = false;
        }
    }
}
