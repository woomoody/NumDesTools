using System.Globalization;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace NumDesTools;

/// <summary>
/// On-demand, per-query-shape narrow indexes. Only detached strings/coordinates survive a read;
/// never retain an NPOI workbook, sheet or cell. One gate also prevents duplicate concurrent loads.
/// Candidate resolution is deliberately NOT cached here: a live hit must always beat a backup hit.
/// </summary>
internal static class LookupQueryCache
{
    internal const long BudgetBytes = 8L * 1024 * 1024;
    private static readonly object Gate = new();
    private static readonly Dictionary<CacheKey, LinkedListNode<Entry>> Entries = new();
    private static readonly LinkedList<Entry> Recency = new();

    // Same-name read-only custom cultures may still have different number/date formats.
    // Weak keys avoid retaining the culture object graph; plain token equality is identity.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<
        CultureInfo,
        object
    > CultureTokens = new();
    private static long _retainedBytes;
    private static long _workbookLoadCount;

    internal static long RetainedBytes
    {
        get
        {
            lock (Gate)
                return _retainedBytes;
        }
    }
    internal static int EntryCount
    {
        get
        {
            lock (Gate)
                return Entries.Count;
        }
    }
    internal static long WorkbookLoadCount
    {
        get
        {
            lock (Gate)
                return _workbookLoadCount;
        }
    }

    internal static void Clear()
    {
        lock (Gate)
        {
            Entries.Clear();
            Entries.TrimExcess();
            Recency.Clear();
            _retainedBytes = 0;
        }
    }

    internal static int FindKeyCol(string root, string path, int row, string value, string sheet) =>
        FindKeyColResult(root, path, row, value, sheet).Position;

    internal static Result FindKeyColResult(string root, string path, int row, string value, string sheet) =>
        Query(root, path, new Shape(Kind.Column, row, 0, sheet), value);

    internal static int FindKeyRow(string root, string path, int col, string value, string sheet) =>
        FindKeyRowResult(root, path, col, value, sheet).Position;

    internal static Result FindKeyRowResult(string root, string path, int col, string value, string sheet) =>
        Query(root, path, new Shape(Kind.Row, col, 0, sheet), value);

    internal static string FindKeyColToRow(
        string root,
        string path,
        int row,
        int outputRow,
        string value,
        string sheet
    ) => FindKeyColToRowResult(root, path, row, outputRow, value, sheet).Text!;

    internal static Result FindKeyColToRowResult(string root, string path, int row, int outputRow, string value, string sheet) =>
        Query(root, path, new Shape(Kind.ColumnToRow, row, outputRow, sheet), value);

    internal static string FindKeyRowToCol(
        string root,
        string path,
        int col,
        int outputCol,
        string value,
        string sheet
    ) => FindKeyRowToColResult(root, path, col, outputCol, value, sheet).Text!;

    internal static Result FindKeyRowToColResult(string root, string path, int col, int outputCol, string value, string sheet) =>
        Query(root, path, new Shape(Kind.RowToColumn, col, outputCol, sheet), value);

    private static Result Query(string root, string path, Shape shape, string value)
    {
        lock (Gate)
        {
            var version = FileVersion.Read(path);
            var key = new CacheKey(
                Normalize(root),
                Normalize(path),
                version,
                shape,
                CultureInfo.CurrentCulture.Name,
                CultureTokens.GetValue(CultureInfo.CurrentCulture, static _ => new object())
            );
            // Null searches have historical sparse-row/negative-cell exception behavior. Mutable
            // custom cultures can change ToString without changing Name. Keep both on the exact path.
            var cacheable = value != null && CultureInfo.CurrentCulture.IsReadOnly;
            if (cacheable && Entries.TryGetValue(key, out var cached))
            {
                Recency.Remove(cached);
                Recency.AddFirst(cached);
                return cached.Value.Values.GetValueOrDefault(value!, Missing(shape));
            }

            // Purge all old versions of this candidate, not just the requested sheet/columns.
            for (var node = Recency.Last; node != null; )
            {
                var previous = node.Previous;
                if (node.Value.Key.Path == key.Path && node.Value.Key.Version != version)
                    Remove(node);
                node = previous;
            }

            using var stream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite
            );
            _workbookLoadCount++;
            using var workbook = new XSSFWorkbook(stream);
            var sheet = workbook.GetSheet(shape.Sheet) ?? workbook.GetSheetAt(0);
            // Evaluate the actual query first, preserving short-circuiting and exception behavior.
            var result = FindExact(sheet, shape, value);
            Entry? entry = null;
            if (cacheable)
            {
                try
                {
                    entry = BuildIndex(key, sheet);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // A later, unrelated cell must not make an otherwise successful lookup fail.
                    // A partial/failed index is never published.
                }
            }
            if (FileVersion.Read(path) != version)
                throw new IOException("Workbook changed during lookup.");
            if (entry != null)
            {
                while (_retainedBytes + entry.Bytes > BudgetBytes && Recency.Last != null)
                    Remove(Recency.Last);
                var node = Recency.AddFirst(entry);
                Entries.Add(key, node);
                _retainedBytes += entry.Bytes;
            }
            return result;
        }
    }

    private static Result FindExact(ISheet sheet, Shape shape, string? value)
    {
        if (shape.Kind is Kind.Column or Kind.ColumnToRow)
        {
            var row = sheet.GetRow(shape.Axis);
            if (row == null)
                return Missing(shape);
            for (var col = row.FirstCellNum; col <= row.LastCellNum; col++)
                if (row.GetCell(col)?.ToString() == value)
                    return At(sheet, shape, col);
        }
        else
        {
            for (var row = sheet.FirstRowNum; row <= sheet.LastRowNum; row++)
                if (sheet.GetRow(row)?.GetCell(shape.Axis)?.ToString() == value)
                    return At(sheet, shape, row);
        }
        return Missing(shape);
    }

    private static Entry? BuildIndex(CacheKey key, ISheet sheet)
    {
        var shape = key.Shape;
        // Conservative retained-object accounting: paths/key/node/dictionary overhead, then 256
        // bytes per distinct key (including capacity slack) PLUS both detached string objects.
        // Abort before adding an oversized value. This is a retention budget, NOT peak memory.
        var bytes =
            2048L
            + StringBytes(key.Root)
            + StringBytes(key.Path)
            + StringBytes(shape.Sheet)
            + StringBytes(key.Culture);
        if (bytes > BudgetBytes)
            return null;
        MakeRoom(bytes);
        var values = new Dictionary<string, Result>(StringComparer.Ordinal);
        var columnSearch = shape.Kind is Kind.Column or Kind.ColumnToRow;
        var sourceRow = columnSearch ? sheet.GetRow(shape.Axis) : null;
        if (columnSearch && sourceRow == null)
            return new Entry(key, values, bytes);
        var first = columnSearch ? sourceRow!.FirstCellNum : sheet.FirstRowNum;
        var last = columnSearch ? sourceRow!.LastCellNum : sheet.LastRowNum;
        for (var index = first; index <= last; index++)
        {
            var text = columnSearch
                ? sourceRow!.GetCell(index)?.ToString()
                : sheet.GetRow(index)?.GetCell(shape.Axis)?.ToString();
            if (text == null || values.ContainsKey(text))
                continue;
            var result = At(sheet, shape, index);
            var cost = 256L + StringBytes(text) + StringBytes(result.Text);
            if (bytes + cost > BudgetBytes)
                return null;
            // The aggregate budget also covers the not-yet-published index while it is built.
            // Do not temporarily retain a full 8 MiB index alongside 8 MiB of old cache data.
            MakeRoom(bytes + cost);
            values.Add(text, result);
            bytes += cost;
        }
        return new Entry(key, values, bytes);
    }

    private static Result At(ISheet sheet, Shape shape, int position) =>
        shape.Kind switch
        {
            Kind.ColumnToRow => new Result(
                true,
                position,
                sheet.GetRow(shape.OutputAxis)?.GetCell(position)?.ToString() ?? string.Empty
            ),
            Kind.RowToColumn => new Result(
                true,
                position,
                sheet.GetRow(position).GetCell(shape.OutputAxis)?.ToString() ?? string.Empty
            ),
            _ => new Result(true, position, null),
        };

    private static Result Missing(Shape shape) =>
        new(false, -1, shape.Kind is Kind.ColumnToRow or Kind.RowToColumn ? "Error未找到" : null);

    private static void MakeRoom(long pendingBytes)
    {
        while (_retainedBytes + pendingBytes > BudgetBytes && Recency.Last != null)
            Remove(Recency.Last);
    }

    private static void Remove(LinkedListNode<Entry> node)
    {
        Entries.Remove(node.Value.Key);
        Recency.Remove(node);
        _retainedBytes -= node.Value.Bytes;
    }

    private static long StringBytes(string? text) => text == null ? 0 : 32L + 2L * text.Length;

    private static string Normalize(string path) =>
        Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)).ToUpperInvariant();

    private enum Kind
    {
        Column,
        Row,
        ColumnToRow,
        RowToColumn,
    }

    private readonly record struct Shape(Kind Kind, int Axis, int OutputAxis, string Sheet);

    internal readonly record struct Result(bool Found, int Position, string? Text);

    private readonly record struct CacheKey(
        string Root,
        string Path,
        FileVersion Version,
        Shape Shape,
        string Culture,
        object CultureIdentity
    );

    private sealed record Entry(CacheKey Key, Dictionary<string, Result> Values, long Bytes);

    private readonly record struct FileVersion(
        long Length,
        long LastWriteUtc,
        long CreatedUtc,
        string Sha256
    )
    {
        internal static FileVersion Read(string path)
        {
            var file = new FileInfo(path);
            if (!file.Exists)
                throw new FileNotFoundException("Workbook not found.", path);
            var length = file.Length;
            var modified = file.LastWriteTimeUtc.Ticks;
            var created = file.CreationTimeUtc.Ticks;
            // Metadata alone can remain unchanged after an external copy/rewrite. Opening
            // and hashing also preserves the old lookup's sharing/read-failure boundary on
            // warm hits, without keeping the NPOI workbook or a second byte[] in memory.
            using var stream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite
            );
            var hash = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(stream));
            file.Refresh();
            if (
                !file.Exists
                || file.Length != length
                || file.LastWriteTimeUtc.Ticks != modified
                || file.CreationTimeUtc.Ticks != created
            )
                throw new IOException("Workbook changed while validating lookup cache.");
            return new FileVersion(length, modified, created, hash);
        }
    }
}
