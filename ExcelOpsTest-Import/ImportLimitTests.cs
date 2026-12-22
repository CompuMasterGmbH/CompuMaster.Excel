using CompuMaster.Excel.ExcelOps;
using NPOI.HSSF.UserModel;
using NPOI.SS.Util;
using NUnit.Framework;

namespace CompuMaster.Excel.ImportTests;

[TestFixture]
public class ImportLimitTests
{
    private static readonly string[] Importers =
    {
        "NPOI", "ExcelDataReader",
#if NET10_0_OR_GREATER
        "Cellwright",
#endif
    };

    private static Task<WorkbookImportResult> Read(string engine, Stream input, WorkbookImportLimits limits,
        CancellationToken token = default) => engine switch
    {
        "NPOI" => Task.FromResult(NpoiWorkbookImporter.ImportWorkbook(input, new NpoiImportOptions
        {
            Limits = limits, CancellationToken = token
        })),
        "ExcelDataReader" => Task.FromResult(ExcelDataReaderWorkbookImporter.ImportValues(input, limits, token)),
#if NET10_0_OR_GREATER
        "Cellwright" => CellwrightWorkbookImporter.ImportWorkbookAsync(input, new CellwrightImportOptions
        {
            Limits = limits
        }, token),
#endif
        _ => throw new ArgumentOutOfRangeException(nameof(engine))
    };

    private static byte[] Source()
    {
        using var source = new HSSFWorkbook();
        var sheet = source.CreateSheet("Data");
        var row = sheet.CreateRow(0);
        row.CreateCell(0).SetCellValue("hello");
        var other = row.CreateCell(2);
        other.SetCellValue(42d);
        var style = source.CreateCellStyle();
        style.DataFormat = source.CreateDataFormat().GetFormat("0.00");
        other.CellStyle = style;
        sheet.AddMergedRegion(new CellRangeAddress(1, 1, 0, 1));
        sheet.AddMergedRegion(new CellRangeAddress(2, 2, 0, 1));
        source.CreateSheet("Second").CreateRow(0).CreateCell(0).SetCellValue(1d);
        using var output = new MemoryStream();
        source.Write(output, true);
        return output.ToArray();
    }

    private sealed class ForwardStream(byte[] bytes) : MemoryStream(bytes)
    {
        /// <inheritdoc/>
        public override bool CanSeek => false;
        /// <inheritdoc/>
        public override long Length => throw new NotSupportedException();
        /// <inheritdoc/>
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
    }

    [TestCaseSource(nameof(Importers))]
    public void RejectsOversizedInputBeforeReadingSeekableStream(string engine)
    {
        using var input = new MemoryStream(new byte[50]) { Position = 2 };
        var error = Assert.ThrowsAsync<WorkbookImportLimitExceededException>(async () =>
        {
            using var result = await Read(engine, input, new() { MaxInputBytes = 47 });
        });
        Assert.That(error!.LimitName, Is.EqualTo("MaxInputBytes"));
        Assert.That(error.Maximum, Is.EqualTo(47));
        Assert.That(input.Position, Is.EqualTo(2));
    }

    [TestCaseSource(nameof(Importers))]
    public void ReadsOnlyOneExtraByteOnForwardStream(string engine)
    {
        using var input = new ForwardStream(new byte[] { 1, 2, 3, 4, 5 });
        Assert.ThrowsAsync<WorkbookImportLimitExceededException>(async () =>
        {
            using var result = await Read(engine, input, new() { MaxInputBytes = 3 });
        });
        Assert.That(input.ReadByte(), Is.EqualTo(5));
    }

    [TestCaseSource(nameof(Importers))]
    public async Task AcceptsExactSizeFromTheCurrentPositionAndLeavesStreamOpen(string engine)
    {
        var bytes = Source();
        using var input = new MemoryStream(new byte[] { 0, 0 }.Concat(bytes).ToArray()) { Position = 2 };
        using var result = await Read(engine, input, new() { MaxInputBytes = bytes.Length });
        Assert.That(result.Report.WorksheetCount, Is.EqualTo(2));
        Assert.That(input.CanRead, Is.True);
        using var forward = new ForwardStream(bytes);
        using var other = await Read(engine, forward, new() { MaxInputBytes = bytes.Length });
        Assert.That(other.Report.CellCount, Is.EqualTo(result.Report.CellCount));
        Assert.That(forward.CanRead, Is.True);
    }

    [TestCaseSource(nameof(Importers))]
    public void RejectsInvalidLimitsAndPreCanceledReads(string engine)
    {
        using var input = new MemoryStream(new byte[5]);
        Assert.ThrowsAsync<ArgumentOutOfRangeException>(async () =>
        {
            using var result = await Read(engine, input, new() { MaxCells = 0 });
        });
        Assert.CatchAsync<OperationCanceledException>(async () =>
        {
            using var result = await Read(engine, input, new(), new CancellationToken(true));
        });
        Assert.That(input.Position, Is.Zero);
    }

    [TestCaseSource(nameof(Importers))]
    public void StopsWhenCreatingOversizedOutput(string engine)
    {
        using var input = new MemoryStream(Source());
        var error = Assert.ThrowsAsync<WorkbookImportLimitExceededException>(async () =>
        {
            using var result = await Read(engine, input, new() { MaxOutputBytes = 64 });
        });
        Assert.That(error!.LimitName, Is.EqualTo("MaxOutputBytes"));
        Assert.That(input.CanRead, Is.True);
    }

    [TestCaseSource(nameof(Importers))]
    public void EnforcesTheStricterPackageSizeWhileWriting(string engine)
    {
        using var input = new MemoryStream(Source());
        var error = Assert.ThrowsAsync<WorkbookImportLimitExceededException>(async () =>
        {
            using var result = await Read(engine, input, new()
            {
                PackageLimits = new OpenXmlPackageLoadLimits(maxInputBytes: 64)
            });
        });
        Assert.That(error!.LimitName, Is.EqualTo("PackageLimits.MaxInputBytes"));
        Assert.That(error.Maximum, Is.EqualTo(64));
    }

    [TestCaseSource(nameof(Importers))]
    public void AppliesMappingAndReportLimits(string engine)
    {
        var bytes = Source();
        void Check(string name, WorkbookImportLimits limits)
        {
            using var input = new MemoryStream(bytes);
            var error = Assert.ThrowsAsync<WorkbookImportLimitExceededException>(async () =>
            {
                using var result = await Read(engine, input, limits);
            });
            Assert.That(error!.LimitName, Is.EqualTo(name));
        }
        Check("MaxReportCharacters", new() { MaxReportCharacters = 5 });
        Check("MaxWorksheets", new() { MaxWorksheets = 1 });
        Check("MaxCellVisits", new() { MaxCellVisits = 1 });
        Check("MaxMergedRanges", new() { MaxMergedRanges = 1 });
        Check("MaxStyles", new() { MaxStyles = 1 });
        Check("MaxTextCharacters", new() { MaxTextCharacters = 3 });
        Check("MaxCells", new() { MaxCells = 1 });
        if (engine == "ExcelDataReader") Check("MaxReportIssues", new() { MaxReportIssues = 1 });
    }

    private sealed class CancelingStream(byte[] bytes, CancellationTokenSource source) : MemoryStream(bytes)
    {
        /// <inheritdoc/>
        public override int Read(byte[] buffer, int offset, int count)
        {
            int read = base.Read(buffer, offset, Math.Min(count, 7));
            source.Cancel();
            return read;
        }

        /// <inheritdoc/>
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            int read = base.Read(buffer.Span[..Math.Min(buffer.Length, 7)]);
            source.Cancel();
            return ValueTask.FromResult(read);
        }
    }

    [TestCaseSource(nameof(Importers))]
    public void StopsAfterCancellationDuringCopy(string engine)
    {
        using var cts = new CancellationTokenSource();
        using var input = new CancelingStream(new byte[64], cts);
        Assert.CatchAsync<OperationCanceledException>(async () =>
        {
            using var result = await Read(engine, input, new(), cts.Token);
        });
        Assert.That(input.Position, Is.EqualTo(7));
    }

    [Test]
    public void ChecksZipExpansionBeforeReadingXlsxFromStream()
    {
        using var input = new MemoryStream();
        using (var source = new OpenXmlExcelDataOperations(null, ExcelDataOperationsBase.OpenMode.CreateFile,
            new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)))
        {
            source.WriteCellValue("Sheet1", 0, 0, "data");
            source.SaveCopyTo(input, ExcelDataOperationsBase.SaveOptionsForDisabledCalculationEngines.NoReset, false);
        }
        input.Position = 0;
        var error = Assert.Throws<InvalidDataException>(() =>
        {
            using var rejected = ExcelDataReaderWorkbookImporter.ImportValues(input, new WorkbookImportLimits
            {
                PackageLimits = new OpenXmlPackageLoadLimits(maxTotalUncompressedBytes: 32)
            });
        });
        Assert.That(error!.Message, Does.Contain("total uncompressed"));
        input.Position = 0;
        using var accepted = ExcelDataReaderWorkbookImporter.ImportValues(input);
        Assert.That(accepted.Report.CellCount, Is.EqualTo(1));
    }

    [Test]
    public void AValuesOnlyImportDoesNotTurnFormulaLikeTextIntoAnExpression()
    {
        using var book = new HSSFWorkbook();
        var row = book.CreateSheet("Data").CreateRow(0);
        row.CreateCell(0).SetCellValue("=SUM(1,2)");
        row.CreateCell(1).SetCellFormula("SUM(1,2)");
        book.GetCreationHelper().CreateFormulaEvaluator().EvaluateAll();
        using var input = new MemoryStream();
        book.Write(input, true);
        input.Position = 0;
        using var result = ExcelDataReaderWorkbookImporter.ImportValues(input);
        Assert.That(result.Report.FormulaCount, Is.Zero);
        Assert.That(result.Workbook.LookupCellValueAsObject("Data", 0, 0, FormulaCalculationMode.UseCachedValueOnly),
            Is.EqualTo("=SUM(1,2)"));
        Assert.That(result.Workbook.LookupCellValueAsObject("Data", 0, 1, FormulaCalculationMode.UseCachedValueOnly),
            Is.EqualTo(3d));
    }

    [Test]
    public void ChecksZipLimitsBeforeReadingXlsb()
    {
        string path = Path.Combine(TestContext.CurrentContext.TestDirectory, "WorkbookNoPassword.xlsb");
        var error = Assert.Throws<InvalidDataException>(() =>
        {
            using var result = ExcelDataReaderWorkbookImporter.ImportValues(path, new WorkbookImportLimits
            {
                PackageLimits = new OpenXmlPackageLoadLimits(maxZipEntries: 1)
            });
        });
        Assert.That(error!.Message, Does.Contain("ZIP entry count"));
    }
}
