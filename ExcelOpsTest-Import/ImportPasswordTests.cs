using System.Security.Cryptography;
using System.Text;
using CompuMaster.Excel.ExcelOps;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NPOI.HSSF.Record.Crypto;
using NPOI.HSSF.UserModel;
using NUnit.Framework;
using static CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase;

namespace CompuMaster.Excel.ImportTests;

[TestFixture]
public class ImportPasswordTests
{
    private static readonly string[] Formats =
    {
        "NPOI.xls", "EDR.xls", "EDR.xlsx", "EDR.xlsb",
#if NET10_0_OR_GREATER
        "Cellwright.xls",
#endif
    };

    private static string Sample(string format, bool encrypted = true) => Path.Combine(
        TestContext.CurrentContext.TestDirectory,
        (encrypted ? "WorkbookPasswordProtected" : "WorkbookNoPassword") + Path.GetExtension(format));

    private static async Task<WorkbookImportResult> Read(string format, string path, Stream? stream, string? password)
    {
        if (format.StartsWith("NPOI", StringComparison.Ordinal))
        {
            var options = new NpoiImportOptions { PasswordForOpening = password };
            return stream == null ? NpoiWorkbookImporter.ImportWorkbook(path, options)
                : NpoiWorkbookImporter.ImportWorkbook(stream, options);
        }
#if NET10_0_OR_GREATER
        if (format.StartsWith("Cellwright", StringComparison.Ordinal))
        {
            var options = new CellwrightImportOptions { PasswordForOpening = password };
            return stream == null ? await CellwrightWorkbookImporter.ImportWorkbookAsync(path, options)
                : await CellwrightWorkbookImporter.ImportWorkbookAsync(stream, options);
        }
#endif
        if (password == null)
            return stream == null ? ExcelDataReaderWorkbookImporter.ImportValues(path)
                : ExcelDataReaderWorkbookImporter.ImportValues(stream);
        return stream == null ? ExcelDataReaderWorkbookImporter.ImportValuesWithPassword(path, password)
            : ExcelDataReaderWorkbookImporter.ImportValuesWithPassword(stream, password);
    }

    private static void VerifyValue(WorkbookImportResult result, string expected = "OK", string? expectedFormula = null)
    {
        // The source password must not encrypt the separate result.
        using var buffer = new MemoryStream();
        result.Workbook.SaveCopyTo(buffer, SaveOptionsForDisabledCalculationEngines.NoReset, false);
        buffer.Position = 0;
        using var doc = SpreadsheetDocument.Open(buffer, false);
        var cell = doc.WorkbookPart!.WorksheetParts.First().Worksheet!.Descendants<Cell>().First();
        Assert.That(cell.CellReference!.Value, Is.EqualTo("A1"));
        var value = cell.DataType?.Value == CellValues.SharedString
            ? doc.WorkbookPart.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>()
                .ElementAt(int.Parse(cell.InnerText, System.Globalization.CultureInfo.InvariantCulture)).InnerText
            : cell.InnerText;
        Assert.That(value, Is.EqualTo(expected));
        if (expectedFormula != null)
        {
            var formula = doc.WorkbookPart.WorksheetParts.First().Worksheet!.Descendants<Cell>()
                .Single(c => c.CellReference?.Value == "B1").CellFormula;
            Assert.That(formula?.Text, Is.EqualTo(expectedFormula));
        }
    }

    [TestCaseSource(nameof(Formats))]
    public async Task ReadsEncryptedAndPlainFilesAndLeavesCallerStreamsOpen(string format)
    {
        foreach (bool encrypted in new[] { true, false })
        {
            var path = Sample(format, encrypted);
            using var fromPath = await Read(format, path, null, "test");
            VerifyValue(fromPath);
            using var input = new MemoryStream(new byte[] { 1, 2 }.Concat(File.ReadAllBytes(path)).ToArray()) { Position = 2 };
            using var fromStream = await Read(format, path, input, "test");
            Assert.That(input.CanRead, Is.True);
            VerifyValue(fromStream);
        }
    }

    [TestCaseSource(nameof(Formats))]
    public void ReportsMissingOrIncorrectPasswordsWithOriginalException(string format)
    {
        var path = Sample(format);
        foreach (var password in new[] { null, "", "wrong-opening-password" })
        foreach (var fromPath in new[] { true, false })
        {
            using var stream = File.OpenRead(path);
            var error = Assert.ThrowsAsync<FilePasswordProtectedMismatchException>(async () =>
            {
                using var result = await Read(format, path, fromPath ? null : stream, password);
            });
            Assert.That(error!.FilePath, Is.EqualTo(fromPath ? path : null));
            Assert.That(error.InnerException, Is.Not.Null);
            Assert.That(error.ToString(), Does.Not.Contain("wrong-opening-password"));
            Assert.That(stream.CanRead, Is.True);
            switch (format)
            {
                case "NPOI.xls":
                    Assert.That(error.InnerException, Is.TypeOf<NPOI.EncryptedDocumentException>());
                    break;
                case "EDR.xls":
                    Assert.That(error.InnerException, Is.TypeOf<ExcelDataReader.Exceptions.InvalidPasswordException>());
                    break;
#if NET10_0_OR_GREATER
                case "Cellwright.xls":
                    Assert.That(error.InnerException, Is.TypeOf<Cellwright.Xls.XlsFormatException>());
                    break;
#endif
                default:
                    Assert.That(error.InnerException, Is.TypeOf<CryptographicException>());
                    break;
            }
        }
    }

    [TestCaseSource(nameof(Formats))]
    public void MalformedInputIsNotReportedAsAWrongPassword(string format)
    {
        using var stream = new MemoryStream(new byte[64]);
        var error = Assert.CatchAsync(async () =>
        {
            using var result = await Read(format, "", stream, "test");
        });
        Assert.That(error, Is.Not.InstanceOf<FilePasswordProtectedMismatchException>());
    }

    [TestCase("NPOI.xls")]
#if NET10_0_OR_GREATER
    [TestCase("Cellwright.xls")]
#endif
    public void EncryptedPackageIsNotABiffPasswordFailure(string format)
    {
        var error = Assert.CatchAsync(async () =>
        {
            using var result = await Read(format, Sample("EDR.xlsx"), null, "test");
        });
        Assert.That(error, Is.Not.InstanceOf<FilePasswordProtectedMismatchException>());
    }

    [TestCase("EDR.xlsb")]
    [TestCase("EDR.xlsx")]
    public void EnforcesPackageLimitsBeforeReadingEncryptedPackages(string format)
    {
        foreach (var limits in new[]
        {
            new OpenXmlPackageLoadLimits(maxZipEntries: 1),
            new OpenXmlPackageLoadLimits(maxPasswordHashIterations: 1),
            new OpenXmlPackageLoadLimits(maxEncryptionInfoBytes: 16)
        })
        {
            Assert.Throws<InvalidDataException>(() =>
            {
                using var result = ExcelDataReaderWorkbookImporter.ImportValuesWithPassword(Sample(format), "test",
                    new WorkbookImportLimits { PackageLimits = limits });
            });
        }
    }

    private static byte[] ProtectedXls(string password, string value)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        var previous = Biff8EncryptionKey.CurrentUserPassword;
        try
        {
            using var book = new HSSFWorkbook();
            var row = book.CreateSheet("Data").CreateRow(0);
            row.CreateCell(0).SetCellValue(value);
            row.CreateCell(1).SetCellFormula("SUM(A:A)");
            using var output = new MemoryStream();
            Biff8EncryptionKey.CurrentUserPassword = password;
            book.Write(output, true);
            return output.ToArray();
        }
        finally { Biff8EncryptionKey.CurrentUserPassword = previous; }
    }

    private static void CheckScopedPassword(byte[] bytes, string password, string expected, string otherPassword)
    {
        var previous = Biff8EncryptionKey.CurrentUserPassword;
        try
        {
            // Even a matching ambient password must not silently unlock a workbook.
            Biff8EncryptionKey.CurrentUserPassword = password;
            using var input = new MemoryStream(bytes);
            Assert.Throws<FilePasswordProtectedMismatchException>(() => NpoiWorkbookImporter.ImportWorkbook(input));
            Assert.That(Biff8EncryptionKey.CurrentUserPassword, Is.EqualTo(password));
            input.Position = 0;
            Assert.Throws<FilePasswordProtectedMismatchException>(() => NpoiWorkbookImporter.ImportWorkbook(input,
                new NpoiImportOptions { PasswordForOpening = otherPassword }));
            Assert.That(Biff8EncryptionKey.CurrentUserPassword, Is.EqualTo(password));
            Biff8EncryptionKey.CurrentUserPassword = otherPassword;
            input.Position = 0;
            using var result = NpoiWorkbookImporter.ImportWorkbook(input, new NpoiImportOptions { PasswordForOpening = password });
            VerifyValue(result, expected, "SUM(A:A)");
            Assert.That(Biff8EncryptionKey.CurrentUserPassword, Is.EqualTo(otherPassword));
            input.Position = 0;
            Assert.Throws<FilePasswordProtectedMismatchException>(() => NpoiWorkbookImporter.ImportWorkbook(input));
            Assert.That(Biff8EncryptionKey.CurrentUserPassword, Is.EqualTo(otherPassword));
        }
        finally { Biff8EncryptionKey.CurrentUserPassword = previous; }
    }

    [Test]
    public void PasswordsAreIsolatedOnReusedAndConcurrentThreads()
    {
        byte[] first = ProtectedXls("first", "Alpha"), second = ProtectedXls("second", "Beta");
        CheckScopedPassword(first, "first", "Alpha", "second");
        CheckScopedPassword(second, "second", "Beta", "first");
        using var start = new Barrier(2);
        Task Worker(byte[] bytes, string password, string value, string other) => Task.Factory.StartNew(() =>
        {
            if (!start.SignalAndWait(TimeSpan.FromSeconds(15))) throw new TimeoutException();
            for (int i = 0; i < 10; i++) CheckScopedPassword(bytes, password, value, other);
        }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
        Task.WaitAll(Worker(first, "first", "Alpha", "second"), Worker(second, "second", "Beta", "first"));
    }
}
