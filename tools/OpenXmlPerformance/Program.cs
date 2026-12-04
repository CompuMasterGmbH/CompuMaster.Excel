using System.Diagnostics;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using CompuMaster.Excel.ExcelOps;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args) => Benchmark.Run(args);
}

internal sealed record Sample(string Case, string Phase, string Mode, string Backend, double? ElapsedMs,
    double? CpuMs, long? AllocatedBytes, long? PeakWorkingSetBytes, double? UploadMs, double? KernelMs,
    double? ReadbackMs, string? FallbackReason, string? Failure = null);

internal sealed class Benchmark(string name, string mode)
{
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private readonly List<Sample> samples = [];

    internal static int Run(string[] args)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        try
        {
            if (args.Length == 0 || args[0] is "-h" or "--help")
            {
                Console.WriteLine("OpenXmlPerformance workbook|io-profile|matrix|corpus|excel [--full] [--gpu|--simulate-gpu-failure|--simulate-gpu-crash] [--manifest FILE] [--filter TEXT] [--scratch DIR] [--cold N] [--warmups N] [--samples N]");
                return 0;
            }

            if (args[0] == "worker")
            {
                if (args[3] == "simulate-crash") return 17;
                var worker = new Benchmark(args[1], args[4]);
                if (args[1].StartsWith("matrix/", StringComparison.Ordinal))
                    MatrixCases.Run(worker, int.Parse(args[1].Split('/')[1]), args[3], int.Parse(args[5]), int.Parse(args[6]));
                else worker.Execute(args[2]);
                Console.WriteLine(JsonSerializer.Serialize(worker.samples));
                return 0;
            }

            bool full = args.Contains("--full");
            string gpu = args.Contains("--simulate-gpu-crash") ? "simulate-crash" :
                args.Contains("--simulate-gpu-failure") ? "simulate" : args.Contains("--gpu") ? "gpu" : "cpu";
            if (gpu != "cpu" && args[0] != "matrix") throw new ArgumentException("GPU options apply to the matrix suite.");
            int cold = Count(args, "--cold", 2);
            int warmups = Count(args, "--warmups", 2);
            int repetitions = Count(args, "--samples", 7);
            if (cold + repetitions == 0) throw new ArgumentException("At least one sample is required.");
            string filter = Option(args, "--filter", "");
            string[] privateFiles = args[0] == "corpus" ? CorpusCases.LoadManifest(Option(args, "--manifest", "")) : [];
            string[] cases = args[0] switch
            {
                "workbook" => WorkbookCases.Names(full).ToArray(),
                "io-profile" => WorkbookCases.IoNames(full, "io-profile").ToArray(),
                "excel" when OperatingSystem.IsWindows() => WorkbookCases.Names(full)
                    .Where(item => !item.EndsWith("linked-full", StringComparison.Ordinal))
                    .Select(item => $"excel/{item}").ToArray(),
                "excel" => throw new PlatformNotSupportedException("The desktop Excel comparison requires Windows and Excel."),
                "corpus" => privateFiles.Select((_, index) => $"private/{index + 1:D4}").ToArray(),
                "matrix" => (full ? new[] { 64, 128, 256, 512, 1024 } : [64, 256, 512])
                    .Select(n => $"matrix/{n}").ToArray(),
                _ => throw new ArgumentException($"Unknown suite '{args[0]}'.")
            };
            cases = cases.Where(item => item.Contains(filter, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (cases.Length == 0) throw new ArgumentException("No benchmark case matches the filter.");
            string scratch = Path.GetFullPath(Option(args, "--scratch", Path.GetTempPath()));
            string root = Directory.CreateDirectory(Path.Combine(scratch, "openxml-perf-" + Guid.NewGuid().ToString("N"))).FullName;
            List<Sample> results = [];
            try
            {
                foreach (string item in cases)
                {
                    Console.Error.WriteLine(item);
                    if (args[0] is "workbook" or "io-profile") WorkbookCases.Prepare(root, item);
                    if (args[0] == "excel") WorkbookCases.Prepare(root, item[6..]);
                    if (args[0] == "corpus") CorpusCases.Prepare(root, item, privateFiles[int.Parse(item.Split('/')[1]) - 1]);
                    for (int i = 0; i < cold; i++) results.AddRange(Worker(item, root, gpu, "fresh-process", 0, 1));
                    if (repetitions == 0) continue;

                    var bench = new Benchmark(item, "warm");
                    if (args[0] == "matrix")
                        results.AddRange(Worker(item, root, gpu, "warm", warmups, repetitions));
                    else if (args[0] == "excel" && OperatingSystem.IsWindows())
                    {
                        using var excel = new ExcelCases();
                        for (int i = 0; i < warmups; i++) excel.Run(bench, root, item[6..]);
                        bench.samples.Clear();
                        for (int i = 0; i < repetitions; i++) excel.Run(bench, root, item[6..]);
                    }
                    else
                    {
                        for (int i = 0; i < warmups; i++) bench.Execute(root);
                        bench.samples.Clear();
                        for (int i = 0; i < repetitions; i++) bench.Execute(root);
                    }
                    results.AddRange(bench.samples);
                }
            }
            finally
            {
                Directory.Delete(root, true);
            }

            var report = new
            {
                Runtime = RuntimeInformation.FrameworkDescription,
                OS = RuntimeInformation.OSDescription,
                Architecture = RuntimeInformation.ProcessArchitecture.ToString(),
                LogicalProcessors = Environment.ProcessorCount,
                Engine = typeof(OpenXmlExcelDataOperations).Assembly
                    .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion,
                GpuRequest = gpu, ColdProcesses = cold, Warmups = warmups, WarmSamples = repetitions,
                Summary = results.Where(sample => sample.Failure is null)
                    .GroupBy(sample => new { sample.Case, sample.Phase, sample.Mode, sample.Backend })
                    .Select(group => new
                    {
                        group.Key.Case, group.Key.Phase, group.Key.Mode, group.Key.Backend,
                        N = group.Count(),
                        MedianMs = OptionalMedian(group.Select(s => s.ElapsedMs)),
                        MinMs = group.Min(s => s.ElapsedMs),
                        MaxMs = group.Max(s => s.ElapsedMs),
                        MedianCpuMs = OptionalMedian(group.Select(s => s.CpuMs)),
                        MedianAllocatedBytes = OptionalMedian(group.Select(s => (double?)s.AllocatedBytes)),
                        PeakWorkingSetBytes = group.Max(s => s.PeakWorkingSetBytes),
                        MedianUploadMs = OptionalMedian(group.Select(s => s.UploadMs)),
                        MedianKernelMs = OptionalMedian(group.Select(s => s.KernelMs)),
                        MedianReadbackMs = OptionalMedian(group.Select(s => s.ReadbackMs)),
                        FallbackReasons = group.Select(s => s.FallbackReason).OfType<string>().Distinct().ToArray()
                    }),
                Failures = results.Where(sample => sample.Failure is not null)
                    .GroupBy(sample => new { sample.Case, sample.Phase, sample.Mode, sample.Failure })
                    .Select(group => new { group.Key.Case, group.Key.Phase, group.Key.Mode, group.Key.Failure, N = group.Count() }),
                Samples = results
            };
            Console.WriteLine(JsonSerializer.Serialize(report, JsonOptions));
            return 0;
        }
        catch (Exception exception)
        {
            Console.Error.WriteLine(exception);
            return 1;
        }
    }

    private static Sample[] Worker(string name, string root, string gpu, string mode, int warmups, int repetitions)
    {
        bool guarded = gpu is "gpu" or "simulate-crash";
        var (samples, failure) = RunWorker(name, root, gpu, mode, warmups, repetitions, guarded);
        if (samples is not null) return samples;
        if (!guarded) throw new InvalidOperationException($"Worker failed for {name}: {failure}");
        Console.Error.WriteLine($"{name}: {failure} Retrying on CPU.");
        var (fallback, fallbackFailure) = RunWorker(name, root, $"fallback:{failure}", mode, warmups, repetitions, false);
        return fallback ?? throw new InvalidOperationException($"CPU fallback worker failed for {name}: {fallbackFailure}");
    }

    private static (Sample[]? Samples, string? Failure) RunWorker(string name, string root, string gpu,
        string mode, int warmups, int repetitions, bool guarded)
    {
        string host = Environment.ProcessPath!;
        var start = new ProcessStartInfo(host) { RedirectStandardOutput = true, UseShellExecute = false };
        if (Path.GetFileNameWithoutExtension(host).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
            start.ArgumentList.Add(Assembly.GetExecutingAssembly().Location);
        foreach (string argument in new[] { "worker", name, root, gpu, mode, warmups.ToString(), repetitions.ToString() })
            start.ArgumentList.Add(argument);
        using Process child = Process.Start(start)!;
        Task<string> output = child.StandardOutput.ReadToEndAsync();
        int timeout = (int)Math.Min(int.MaxValue, 30_000L + (warmups + (long)repetitions) * 5_000L);
        if (guarded && !child.WaitForExit(timeout))
        {
            try { child.Kill(entireProcessTree: true); }
            catch (InvalidOperationException) when (child.HasExited) { }
            child.WaitForExit();
            return (null, "GPU worker timed out.");
        }
        child.WaitForExit();
        if (child.ExitCode != 0) return (null, $"Worker exited with code {child.ExitCode}.");
        try
        {
            Sample[]? entries = JsonSerializer.Deserialize<Sample[]>(output.GetAwaiter().GetResult());
            return entries is { Length: > 0 } ? (entries, null) : (null, "Worker returned no samples.");
        }
        catch (JsonException)
        {
            return (null, "Worker returned invalid JSON.");
        }
    }

    private void Execute(string root)
    {
        if (name.StartsWith("private/", StringComparison.Ordinal))
            CorpusCases.Run(this, root, name);
        else if (name.StartsWith("excel/", StringComparison.Ordinal) && OperatingSystem.IsWindows())
        {
            using var excel = new ExcelCases();
            excel.Run(this, root, name[6..]);
        }
        else
            WorkbookCases.Run(this, root, name);
    }

    internal void DiscardSamples() => samples.Clear();

    internal void RecordFailure(string phase, string failure) =>
        samples.Add(new Sample(name, phase, mode, "cpu", null, null, null, null, null, null, null, null, failure));

    internal T Measure<T>(string phase, Func<T> operation, string backend = "cpu",
        Func<T, (string Backend, double? Upload, double? Kernel, double? Readback, string? Reason)>? metrics = null,
        Process? application = null)
    {
        using Process? current = application is null ? Process.GetCurrentProcess() : null;
        Process process = application ?? current!;
        process.Refresh();
        TimeSpan cpu = process.TotalProcessorTime;
        long allocated = application is null ? GC.GetTotalAllocatedBytes(precise: true) : 0;
        long started = Stopwatch.GetTimestamp();
        T value = operation();
        double elapsed = Stopwatch.GetElapsedTime(started).TotalMilliseconds;
        process.Refresh();
        double cpuMs = (process.TotalProcessorTime - cpu).TotalMilliseconds;
        long? bytes = application is null ? GC.GetTotalAllocatedBytes(precise: true) - allocated : null;
        var data = metrics is null ? (backend, null, null, null, null) : metrics(value);
        samples.Add(new Sample(name, phase, mode, data.Item1, elapsed, cpuMs, bytes, process.PeakWorkingSet64,
            data.Item2, data.Item3, data.Item4, data.Item5));
        return value;
    }

    internal void Measure(string phase, Action operation) =>
        Measure(phase, () => { operation(); return true; });

    private static string Option(string[] args, string name, string fallback)
    {
        int index = Array.IndexOf(args, name);
        return index < 0 ? fallback : args[index + 1];
    }

    private static int Count(string[] args, string option, int fallback) =>
        int.TryParse(Option(args, option, fallback.ToString()), out int value) && value >= 0
            ? value : throw new ArgumentException($"{option} must be a nonnegative integer.");

    private static double Median(IEnumerable<double> values)
    {
        double[] sorted = values.Order().ToArray();
        return (sorted[(sorted.Length - 1) / 2] + sorted[sorted.Length / 2]) / 2;
    }

    private static double? OptionalMedian(IEnumerable<double?> values)
    {
        double[] present = values.OfType<double>().ToArray();
        return present.Length == 0 ? null : Median(present);
    }
}
