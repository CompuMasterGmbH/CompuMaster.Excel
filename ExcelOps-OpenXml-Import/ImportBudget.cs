namespace CompuMaster.Excel.ExcelOps;

internal sealed class ImportBudget
{
    private long visits, text, reports;
    private int merges;
    // A converter may report a second exception when it closes an incomplete ZIP archive.
    internal WorkbookImportLimitExceededException? Failure { get; private set; }
    internal WorkbookImportLimits Limits { get; }
    internal CancellationToken Token { get; }

    internal ImportBudget(WorkbookImportLimits limits, CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(limits);
        token.ThrowIfCancellationRequested();
        Limits = limits.Snapshot();
        Token = token;
    }

    internal void Check(long value, long maximum, string name)
    {
        Token.ThrowIfCancellationRequested();
        if (value > maximum) throw Failure ??= new WorkbookImportLimitExceededException(name, maximum);
    }

    internal void Visit(int count = 1) => Check(visits += count, Limits.MaxCellVisits, nameof(Limits.MaxCellVisits));
    internal void Text(long count) => Check(text += count, Limits.MaxTextCharacters, nameof(Limits.MaxTextCharacters));
    internal void Merge() => Check(++merges, Limits.MaxMergedRanges, nameof(Limits.MaxMergedRanges));
    internal void Sheets(int count) => Check(count, Limits.MaxWorksheets, nameof(Limits.MaxWorksheets));
    internal void Cells(int count) => Check(count, Limits.MaxCells, nameof(Limits.MaxCells));
    internal void Styles(int count) => Check(count, Limits.MaxStyles, nameof(Limits.MaxStyles));

    internal void Issue(int count, WorkbookImportIssue issue)
    {
        Check(count, Limits.MaxReportIssues, nameof(Limits.MaxReportIssues));
        reports += (long)issue.Message.Length + (issue.SheetName?.Length ?? 0) + (issue.Address?.Length ?? 0)
            + (issue.OriginalFormula?.Length ?? 0) + (issue.ImportedFormula?.Length ?? 0);
        Check(reports, Limits.MaxReportCharacters, nameof(Limits.MaxReportCharacters));
    }

    internal void CopyInput(Stream input, MemoryStream target)
    {
        CheckSource(input);
        var buffer = new byte[32768];
        while (true)
        {
            int read = input.Read(buffer, 0, Request(target.Length, buffer.Length));
            if (!Append(target, buffer, read)) return;
        }
    }

    internal async Task CopyInputAsync(Stream input, MemoryStream target)
    {
        CheckSource(input);
        var buffer = new byte[32768];
        while (true)
        {
            int read = await input.ReadAsync(buffer.AsMemory(0, Request(target.Length, buffer.Length)), Token).ConfigureAwait(false);
            if (!Append(target, buffer, read)) return;
        }
    }

    private void CheckSource(Stream input)
    {
        if (input.CanSeek) Check(input.Length - input.Position, Limits.MaxInputBytes, nameof(Limits.MaxInputBytes));
    }

    private int Request(long length, int size)
    {
        Token.ThrowIfCancellationRequested();
        // Read at most one extra byte to distinguish exact-length input from an overrun.
        long remaining = Limits.MaxInputBytes - length;
        return remaining >= size ? size : (int)remaining + 1;
    }

    private bool Append(MemoryStream target, byte[] buffer, int read)
    {
        Check(target.Length + read, Limits.MaxInputBytes, nameof(Limits.MaxInputBytes));
        if (read == 0) { target.Position = 0; return false; }
        target.Write(buffer, 0, read);
        return true;
    }

    // Both BIFF and encrypted packages use a compound container. Only the latter
    // need the Open XML password-work and ZIP limits before ExcelDataReader runs.
    internal MemoryStream? OpenEncryptedPackage(MemoryStream snapshot, string? password, string? path)
    {
        if (!OfficePackageEncryption.IsCompoundFile(snapshot)) return null;
        using (var input = new MemoryStream(snapshot.GetBuffer(), 0, (int)snapshot.Length, writable: false))
        using (var root = OpenMcdf.RootStorage.Open(input, OpenMcdf.StorageModeFlags.LeaveOpen))
        {
            if (!root.TryOpenStream("EncryptedPackage", out var package)) return null;
            package.Dispose();
        }

        CheckPackageSize(snapshot.Length);
        var options = new ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadOnly)
        {
            PasswordForOpening = password
        };
        OfficeFileEncryption encryption = null!;
        return OfficePackageEncryption.OpenPackage(snapshot, options, path, Limits.PackageLimits, ref encryption);
    }

    internal void ValidatePackage(MemoryStream stream)
    {
        CheckPackageSize(stream.Length);
        OpenXmlExcelDataOperations.ValidateImportPackage(stream, Limits.PackageLimits, Token);
        stream.Position = 0;
    }

    private void CheckPackageSize(long size) =>
        Check(size, Limits.PackageLimits.MaxInputBytes, "PackageLimits.MaxInputBytes");

    internal MemoryStream CreateOutput() => new OutputStream(this);

    // Check growth while the SDK and the converter write and patch ZIP entries.
    private sealed class OutputStream(ImportBudget owner) : MemoryStream
    {
        private void Ensure(long end)
        {
            owner.Check(end, owner.Limits.MaxOutputBytes, nameof(WorkbookImportLimits.MaxOutputBytes));
            owner.CheckPackageSize(end);
        }

        /// <inheritdoc/>
        public override void SetLength(long value) { Ensure(value); base.SetLength(value); }
        /// <inheritdoc/>
        public override void WriteByte(byte value) { Ensure(Position + 1); base.WriteByte(value); }
        /// <inheritdoc/>
        public override void Write(byte[] buffer, int offset, int count)
        {
            Ensure(Position + count);
            base.Write(buffer, offset, count);
        }
        /// <inheritdoc/>
        public override void Write(ReadOnlySpan<byte> buffer)
        {
            Ensure(Position + buffer.Length);
            base.Write(buffer);
        }
        /// <inheritdoc/>
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
        {
            Ensure(Position + count);
            return base.WriteAsync(buffer, offset, count, cancellationToken);
        }
        /// <inheritdoc/>
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            Ensure(Position + buffer.Length);
            return base.WriteAsync(buffer, cancellationToken);
        }
    }
}
