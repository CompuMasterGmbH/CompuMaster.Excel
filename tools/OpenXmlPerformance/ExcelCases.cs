using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;

[SupportedOSPlatform("windows")]
internal sealed class ExcelCases : IDisposable
{
    private const int Manual = -4135;
    private const int Automatic = -4105;
    private dynamic? application;
    private dynamic? books;
    private dynamic? control;
    private Process? process;
    private readonly string backend;

    internal ExcelCases()
    {
        Type type = Type.GetTypeFromProgID("Excel.Application", throwOnError: true)!;
        try
        {
            application = Activator.CreateInstance(type)!;
            application.Visible = false;
            application.DisplayAlerts = false;
            application.EnableEvents = false;
            application.ScreenUpdating = false;
            application.AutomationSecurity = 3; // msoAutomationSecurityForceDisable
            books = application.Workbooks;
            control = books.Add();
            application.Calculation = Manual;
            backend = $"excel-desktop {application.Version}.{application.Build}";
            GetWindowThreadProcessId((nint)(int)application.Hwnd, out uint pid);
            process = Process.GetProcessById((int)pid);
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    internal void Run(Benchmark bench, string root, string name)
    {
        string folder = WorkbookCases.Folder(root, name);
        string[] fields = name.Split('/');
        if (fields[0] == "links") RunLinks(bench, folder, fields);
        else RunFile(bench, folder, fields);
    }

    private void RunFile(Benchmark bench, string folder, string[] fields)
    {
        string output = Path.Combine(folder, "output.xlsx");
        dynamic? workbook = null;
        dynamic? saved = null;
        try
        {
            workbook = Timed(bench, "open-file", () => Open(Path.Combine(folder, "input.xlsx")));
            if (fields[0] == "numeric")
            {
                int size = int.Parse(fields[2]);
                Timed(bench, "recalc-full-mmult", () => { application!.CalculateFull(); });
                Timed(bench, "save-copy-calculated", () => { workbook.SaveCopyAs(output); });
                saved = Open(output);
                double expected = 0;
                for (int k = 0; k < size; k++)
                    expected += MatrixCases.LeftValue(k) * MatrixCases.RightValue(k * size);
                double value = Convert.ToDouble(Read(saved, 0, size * 2));
                if (!double.IsFinite(value) || Math.Abs(value - expected) > 1e-10 * Math.Max(1, Math.Abs(expected)))
                    throw new InvalidDataException("Excel MMULT did not preserve the expected result.");
                return;
            }

            double first = Timed(bench, "first-cell-access", () => Convert.ToDouble(Read(workbook, 0, 0)));
            WorkbookCases.Equal(0, first);
            Timed(bench, "save-copy-unmodified", () => { workbook.SaveCopyAs(output); });
            saved = Open(output);
            WorkbookCases.Equal(0, Convert.ToDouble(Read(saved, 0, 0)));
            Close(saved);
            saved = null;
            File.Delete(output);
            Timed(bench, "write-one-cell", () => Write((object)workbook, WorkbookCases.EditValue));
            Timed(bench, "save-copy-modified", () => { workbook.SaveCopyAs(output); });
            saved = Open(output);
            WorkbookCases.Equal(WorkbookCases.EditValue, Convert.ToDouble(Read(saved, 0, 0)));
        }
        finally
        {
            Close(saved);
            Close(workbook);
            File.Delete(output);
        }
    }

    private void RunLinks(Benchmark bench, string folder, string[] fields)
    {
        (int depth, int fanout) = WorkbookCases.Size(fields);
        var opened = new List<object>();
        try
        {
            for (int level = 0; level <= depth; level++) opened.Add(Open(WorkbookCases.LinkFile(folder, level)));
            int source = WorkbookCases.SourceValue;
            if (fields[3] == "session-edit")
            {
                application!.CalculateFull();
                application.Calculation = Automatic;
                source = WorkbookCases.EditValue;
                Timed(bench, "recalc-edit", () => Write(opened[0], source));
            }
            else
            {
                // Excel's full calculation covers all open workbooks in this private session.
                Timed(bench, "recalc-full-open-session", () => { application!.CalculateFull(); });
            }
            for (int branch = 0; branch < fanout; branch++)
            {
                WorkbookCases.Equal(source + depth + branch, Convert.ToDouble(Read(opened[^1], 0, branch)));
                WorkbookCases.Equal(WorkbookCases.SourceValue + WorkbookCases.GraphRows - 1 + depth + branch,
                    Convert.ToDouble(Read(opened[^1], WorkbookCases.GraphRows - 1, branch)));
            }
        }
        finally
        {
            application!.Calculation = Manual;
            for (int i = opened.Count - 1; i >= 0; i--) Close(opened[i]);
        }
    }

    private object Open(string path) => (object)books!.Open(path, 0, true);

    private static object Read(object workbook, int row, int column) =>
        WithCell(workbook, WorkbookCases.Address(row, column), cell => (object)cell.Value2);

    private static void Write(object workbook, double value) =>
        WithCell(workbook, "A1", cell => { cell.Value2 = value; return true; });

    private static T WithCell<T>(object workbook, string address, Func<dynamic, T> operation)
    {
        dynamic worksheets = ((dynamic)workbook).Worksheets;
        dynamic? sheet = null;
        dynamic? cell = null;
        try
        {
            sheet = worksheets.Item[1];
            cell = sheet.Range[address];
            return operation(cell);
        }
        finally
        {
            Release(cell);
            Release(sheet);
            Release(worksheets);
        }
    }

    private T Timed<T>(Benchmark bench, string phase, Func<T> operation) =>
        bench.Measure(phase, operation, backend, application: process);

    private void Timed(Benchmark bench, string phase, Action operation) =>
        Timed(bench, phase, () => { operation(); return true; });

    private static void Close(object? value)
    {
        if (value is null) return;
        try { ((dynamic)value).Close(false); }
        finally { Release(value); }
    }

    private static void Release(object? value)
    {
        if (value is not null) Marshal.FinalReleaseComObject(value);
    }

    public void Dispose()
    {
        try
        {
            try { Close(control); }
            finally { application?.Quit(); }
        }
        finally
        {
            Release(books);
            Release(application);
            process?.Dispose();
        }
    }

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(nint window, out uint processId);
}
