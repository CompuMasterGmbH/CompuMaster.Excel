using Avalonia;
using CompuMaster.Excel.ExcelOps;

namespace CompuMaster.Excel.Avalonia;

internal readonly record struct PreviewCellAddress(int Row, int Column);

internal readonly record struct PreviewAxisCell(int Index, double Offset, double Length)
{
    internal double End => Offset + Length;
}

internal readonly record struct PreviewMerge(PreviewCellAddress Anchor, PreviewCellAddress End, Rect Bounds);

internal sealed class WorksheetPreviewReader(OpenXmlExcelDataOperations workbook, string name, int rowCount, int columnCount,
    bool showConditionalFormatting)
{
    internal const int RowsPerRead = 64;
    internal const int ColumnsPerRead = 32;
    private const int MaxCachedBlocks = 16;
    private const int MaxHiddenBlocks = 32;

    private readonly Dictionary<PreviewCellAddress, OpenXmlWorksheetPreview> _blocks = new();
    private readonly Queue<PreviewCellAddress> _blockOrder = new();

    internal int RowCount { get; } = rowCount;
    internal int ColumnCount { get; } = columnCount;

    internal OpenXmlWorksheetPreview GetBlock(int row, int column)
    {
        var start = new PreviewCellAddress(row - row % RowsPerRead, column - column % ColumnsPerRead);
        if (_blocks.TryGetValue(start, out var block))
            return block;

        block = workbook.ReadWorksheetPreview(name, start.Row, start.Column,
            Math.Min(RowsPerRead, RowCount - start.Row), Math.Min(ColumnsPerRead, ColumnCount - start.Column),
            showConditionalFormatting);
        if (_blocks.Count >= MaxCachedBlocks)
            _blocks.Remove(_blockOrder.Dequeue());

        _blocks.Add(start, block);
        _blockOrder.Enqueue(start);
        return block;
    }

    internal int FindVisibleRow(int row, int column, int direction) => FindVisible(row, RowCount, direction,
        RowsPerRead, start => GetBlock(start, column).RowHeights);

    internal int FindVisibleColumn(int row, int column, int direction) => FindVisible(column, ColumnCount, direction,
        ColumnsPerRead, start => GetBlock(row, start).ColumnWidths);

    internal static bool IsVisibleSize(double size) => double.IsFinite(size) && size > 0;

    private static int FindVisible(int start, int count, int direction, int blockSize,
        Func<int, IReadOnlyList<double>> getSizes)
    {
        var block = start - start % blockSize;
        var limit = block + direction * blockSize * MaxHiddenBlocks;
        while (block >= 0 && block < count && block != limit)
        {
            var sizes = getSizes(block);
            var offset = direction > 0 ? Math.Max(0, start - block) : Math.Min(sizes.Count - 1, start - block);
            while (offset >= 0 && offset < sizes.Count)
            {
                if (IsVisibleSize(sizes[offset]))
                    return block + offset;

                offset += direction;
            }

            block += blockSize * direction;
        }

        return -1;
    }
}

internal sealed class WorksheetPreviewViewport
{
    private const int MaxVisibleRows = 256;
    private const int MaxVisibleColumns = 128;
    private const int MaxDimensionReads = 32;
    private const int MaxVisibleBlocksPerAxis = 8;

    private readonly Dictionary<int, PreviewAxisCell> _rowsByIndex;
    private readonly Dictionary<int, PreviewAxisCell> _columnsByIndex;
    private readonly Dictionary<PreviewCellAddress, OpenXmlWorksheetPreviewCell> _cells;
    private readonly Dictionary<PreviewCellAddress, PreviewMerge> _mergedCells = new();
    private readonly List<PreviewMerge> _merges = [];

    private WorksheetPreviewViewport(List<PreviewAxisCell> rows, List<PreviewAxisCell> columns,
        Dictionary<PreviewCellAddress, OpenXmlWorksheetPreviewCell> cells)
    {
        Rows = rows;
        Columns = columns;
        _rowsByIndex = rows.ToDictionary(item => item.Index);
        _columnsByIndex = columns.ToDictionary(item => item.Index);
        _cells = cells;
    }

    internal IReadOnlyList<PreviewAxisCell> Rows { get; }
    internal IReadOnlyList<PreviewAxisCell> Columns { get; }
    internal IReadOnlyList<PreviewMerge> Merges => _merges;
    internal IEnumerable<KeyValuePair<PreviewCellAddress, OpenXmlWorksheetPreviewCell>> Cells => _cells;
    internal bool HasRow(int row) => _rowsByIndex.ContainsKey(row);
    internal bool HasColumn(int column) => _columnsByIndex.ContainsKey(column);

    internal PreviewMerge? GetMerge(PreviewCellAddress cell) =>
        _mergedCells.TryGetValue(cell, out var merge) ? merge : null;

    internal OpenXmlWorksheetPreviewCell? GetCell(PreviewCellAddress position) =>
        (HasRow(position.Row) && HasColumn(position.Column)) || _mergedCells.ContainsKey(position)
            ? _cells.GetValueOrDefault(position)
            : null;

    internal PreviewCellAddress? HitTest(Point position)
    {
        var row = FindAxisCell(Rows, position.Y);
        var column = FindAxisCell(Columns, position.X);
        if (row is null || column is null)
            return null;

        var cell = new PreviewCellAddress(row.Value.Index, column.Value.Index);
        return GetMerge(cell)?.Anchor ?? cell;
    }

    internal Rect? GetCellBounds(PreviewCellAddress position)
    {
        if (_mergedCells.TryGetValue(position, out var merge))
            return merge.Bounds;

        return _rowsByIndex.TryGetValue(position.Row, out var row) &&
            _columnsByIndex.TryGetValue(position.Column, out var column)
            ? new Rect(column.Offset, row.Offset, column.Length, row.Length)
            : null;
    }

    internal static WorksheetPreviewViewport Read(WorksheetPreviewReader reader,
        OpenXmlWorksheetPreviewInfo sheet, int firstRow, int firstColumn, double height, double width)
    {
        var rows = new List<PreviewAxisCell>();
        var columns = new List<PreviewAxisCell>();
        AppendAxis(rows, reader.RowCount, sheet.FrozenRows, firstRow, height, MaxVisibleRows, WorksheetPreviewReader.RowsPerRead,
            start => reader.GetBlock(start, firstColumn).RowHeights);
        AppendAxis(columns, reader.ColumnCount, sheet.FrozenColumns, firstColumn, width, MaxVisibleColumns, WorksheetPreviewReader.ColumnsPerRead,
            start => reader.GetBlock(firstRow, start).ColumnWidths);
        LimitBlocks(rows, WorksheetPreviewReader.RowsPerRead);
        LimitBlocks(columns, WorksheetPreviewReader.ColumnsPerRead);

        var cells = new Dictionary<PreviewCellAddress, OpenXmlWorksheetPreviewCell>();
        var viewport = new WorksheetPreviewViewport(rows, columns, cells);
        var loadedMerges = new HashSet<(PreviewCellAddress Start, PreviewCellAddress End)>();
        var rowTiles = GetBlockStarts(rows, WorksheetPreviewReader.RowsPerRead);
        var columnTiles = GetBlockStarts(columns, WorksheetPreviewReader.ColumnsPerRead);
        foreach (var row in rowTiles)
        foreach (var column in columnTiles)
        {
            var block = reader.GetBlock(row, column);
            foreach (var cell in block.Cells)
                cells[new PreviewCellAddress(cell.RowIndex, cell.ColumnIndex)] = cell;

            foreach (var range in block.MergedRanges)
            {
                var start = new PreviewCellAddress(range.AddressStart.RowIndex, range.AddressStart.ColumnIndex);
                var end = new PreviewCellAddress(range.AddressEnd.RowIndex, range.AddressEnd.ColumnIndex);
                if (loadedMerges.Add((start, end)))
                    viewport.AddMerge(start, end);
            }
        }

        return viewport;
    }

    private void AddMerge(PreviewCellAddress start, PreviewCellAddress end)
    {
        var firstRow = FindAtOrAfter(Rows, start.Row);
        var firstColumn = FindAtOrAfter(Columns, start.Column);
        var endRow = FindAtOrAfter(Rows, end.Row + 1);
        var endColumn = FindAtOrAfter(Columns, end.Column + 1);
        if (endRow <= firstRow || endColumn <= firstColumn)
            return;

        var bounds = new Rect(Columns[firstColumn].Offset, Rows[firstRow].Offset,
            Columns[endColumn - 1].End - Columns[firstColumn].Offset,
            Rows[endRow - 1].End - Rows[firstRow].Offset);
        var merge = new PreviewMerge(start, end, bounds);
        _merges.Add(merge);
        _mergedCells[start] = merge;
        for (var y = firstRow; y < endRow; y++)
        for (var x = firstColumn; x < endColumn; x++)
            _mergedCells[new PreviewCellAddress(Rows[y].Index, Columns[x].Index)] = merge;
    }

    private static int FindAtOrAfter(IReadOnlyList<PreviewAxisCell> cells, int index)
    {
        var start = 0;
        var end = cells.Count;
        while (start < end)
        {
            var middle = start + (end - start) / 2;
            if (cells[middle].Index < index)
                start = middle + 1;
            else
                end = middle;
        }

        return start;
    }

    private static PreviewAxisCell? FindAxisCell(IReadOnlyList<PreviewAxisCell> cells, double position)
    {
        foreach (var cell in cells)
            if (position >= cell.Offset && position < cell.End)
                return cell;

        return null;
    }

    private static void AppendAxis(List<PreviewAxisCell> result, int extent, int frozen, int first,
        double size, int maxVisible, int blockSize, Func<int, IReadOnlyList<double>> read)
    {
        var end = AppendAxisBand(result, 0, Math.Min(frozen, extent), 0, size, maxVisible, blockSize, read);
        AppendAxisBand(result, Math.Max(first, frozen), extent, end, size, maxVisible, blockSize, read);
    }

    private static double AppendAxisBand(List<PreviewAxisCell> result, int first, int extent,
        double offset, double size, int maxVisible, int blockSize, Func<int, IReadOnlyList<double>> read)
    {
        var firstBlock = first - first % blockSize;
        for (var start = firstBlock; start < extent && offset < size && result.Count < maxVisible &&
            (start - firstBlock) / blockSize < MaxDimensionReads; start += blockSize)
        {
            var lengths = read(start);
            var limit = Math.Min(lengths.Count, extent - start);
            for (var i = Math.Max(first - start, 0); i < limit && offset < size && result.Count < maxVisible; i++)
            {
                if (!WorksheetPreviewReader.IsVisibleSize(lengths[i]))
                    continue;

                result.Add(new PreviewAxisCell(start + i, offset, lengths[i]));
                offset += lengths[i];
            }
        }

        return offset;
    }

    private static IEnumerable<int> GetBlockStarts(IReadOnlyList<PreviewAxisCell> axis, int size) =>
        axis.Select(cell => cell.Index - cell.Index % size).Distinct();

    private static void LimitBlocks(List<PreviewAxisCell> axis, int blockSize)
    {
        var oldBlock = -1;
        var blockCount = 0;
        for (var index = 0; index < axis.Count; index++)
        {
            var block = axis[index].Index / blockSize;
            if (block == oldBlock)
                continue;

            if (++blockCount > MaxVisibleBlocksPerAxis)
            {
                axis.RemoveRange(index, axis.Count - index);
                return;
            }

            oldBlock = block;
        }
    }
}
