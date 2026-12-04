using CompuMaster.Excel.ExcelOps;

internal static class CorpusCases
{
    internal static string[] LoadManifest(string manifest)
    {
        string location = Path.GetFullPath(manifest);
        string parent = Path.GetDirectoryName(location)!;
        string[] paths = File.ReadLines(location).Select(line => line.Trim())
            .Where(line => line.Length > 0 && !line.StartsWith('#'))
            .Select(line => Path.GetFullPath(line, parent)).ToArray();
        if (paths.Length == 0) throw new ArgumentException("The private workbook manifest is empty.");
        for (int i = 0; i < paths.Length; i++)
            if (!Path.GetExtension(paths[i]).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) || !File.Exists(paths[i]))
                throw new ArgumentException($"Manifest entry {i + 1} must name an existing XLSX file.");
        return paths;
    }

    internal static void Prepare(string root, string name, string input)
    {
        string folder = Directory.CreateDirectory(Folder(root, name)).FullName;
        File.WriteAllText(Path.Combine(folder, "input-path.txt"), input);
    }

    internal static void Run(Benchmark bench, string root, string name)
    {
        string folder = Folder(root, name);
        string input = File.ReadAllText(Path.Combine(folder, "input-path.txt"));
        string saved = Path.Combine(folder, "output.xlsx");
        string phase = "open-file";
        try
        {
            using var book = bench.Measure(phase, () => WorkbookCases.Open(input));
            phase = "save-copy-unmodified";
            bench.Measure(phase, () => WorkbookCases.Save(book, saved));
            File.Delete(saved);
            phase = "recalc-full-cached-links";
            bench.Measure(phase, () => book.RecalculateAll(OpenXmlExternalReferenceMode.UseCachedLinkValues));
            phase = "save-copy-calculated";
            bench.Measure(phase, () => WorkbookCases.Save(book, saved));
            phase = "verify-saved-package";
            using var verified = WorkbookCases.Open(saved);
        }
        catch (Exception exception) when (exception is not (OutOfMemoryException or OperationCanceledException))
        {
            bench.RecordFailure(phase, exception.GetType().Name);
        }
        finally
        {
            File.Delete(saved);
        }
    }

    private static string Folder(string root, string name) => Path.Combine(root, name.Replace('/', '-'));
}
