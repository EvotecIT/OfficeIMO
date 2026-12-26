using System.Collections;

namespace OfficeIMO.BrowserData;

/// <summary>
/// Reads tables of an SQLite 3 database file and its write-ahead log. It only follows the tables it is asked for, so rows
/// that were deleted and still sit in unused pages never appear.
/// </summary>
/// <remarks>Layout: https://www.sqlite.org/fileformat2.html. Damage is reported as <see cref="InvalidDataException"/>.</remarks>
internal sealed class SqliteDatabase : IDisposable {
    // SQLite itself gives up on deeper trees.
    private const int DeepestTree = 20;
    private const int InteriorIndex = 2, InteriorTable = 5, LeafIndex = 10, LeafTable = 13;
    private const long LockBytes = 0x40000000;

    private readonly Stream _file;
    private readonly Stream? _log;
    private readonly Dictionary<uint, long> _logged;
    private readonly KeyValuePair<uint, byte[]>[] _cache = Array.Empty<KeyValuePair<uint, byte[]>>();
    private readonly object _reading = new();
    private readonly int _pageSize, _usable;
    private readonly uint _pageCount;
    private readonly bool _hasPointerPages;
    private readonly Dictionary<string, SqliteTable> _tables = new(StringComparer.OrdinalIgnoreCase);
    // The row that each overflow page read by Find belongs to. Rows that share one could repeat a large value without end.
    private readonly Dictionary<uint, (uint Table, long Row)> _owners = new();

    /// <param name="file">The database, which this instance closes.</param>
    /// <param name="log">Its <c>-wal</c> file, or null. Only what it holds up to the last complete transaction counts.</param>
    /// <param name="cancellationToken">Cancels the opening.</param>
    internal SqliteDatabase(Stream file, Stream? log, CancellationToken cancellationToken) {
        (_file, _log) = (file, log);
        SqliteLog? committed = log == null ? null : SqliteLog.Read(log, cancellationToken);
        _logged = committed?.Pages ?? new Dictionary<uint, long>();
        Encoding = Encoding.UTF8;
        if (_logged.Count == 0 && file.Length == 0) return;

        var header = new byte[100];
        if (_logged.TryGetValue(1, out long position)) ReadAt(_log!, position, header, header.Length);
        else if (file.Length < header.Length) throw new InvalidDataException("The file isn't an SQLite database.");
        else ReadAt(file, 0, header, header.Length);
        if (System.Text.Encoding.ASCII.GetString(header, 0, 16) != "SQLite format 3\0") throw new InvalidDataException("The file isn't an SQLite database, or it is encrypted.");
        _pageSize = header[16] << 8 | header[17];
        if (_pageSize == 1) _pageSize = 65536;
        _usable = _pageSize - header[20];
        if (_pageSize < 512 || (_pageSize & _pageSize - 1) != 0 || _usable < 480 || header[21] != 64 || header[22] != 32 || header[23] != 32)
            throw new InvalidDataException("The database header is damaged.");
        if (header[19] > 2 || Number(header, 44) > 4) throw new NotSupportedException("The database was made by a newer SQLite version that this library can't read.");
        if (committed != null && _logged.Count > 0 && committed.PageSize != _pageSize) throw new InvalidDataException("The database and its write-ahead log don't belong together.");

        long held = file.Length / _pageSize, stated = Number(header, 28);
        // Old versions didn't maintain the page count. It counts when it was written together with the change counter.
        bool isStated = stated != 0 && Number(header, 24) == Number(header, 92);
        long count = _logged.Count > 0 ? committed!.PageCount : isStated ? stated : held;
        if (count > held + _logged.Count) throw new InvalidDataException($"The database is cut off: it has {held} of {count} pages.");
        _pageCount = checked((uint)count);
        // Visits refer to pages all over the file. This keeps up to 8 MiB of them.
        _cache = new KeyValuePair<uint, byte[]>[Math.Max(1, Math.Min(count, 8 * 1024 * 1024 / _pageSize))];
        _hasPointerPages = Number(header, 52) != 0;
        Encoding = Number(header, 56) switch {
            0 or 1 => Encoding.UTF8,
            2 => Encoding.Unicode,
            3 => Encoding.BigEndianUnicode,
            _ => throw new InvalidDataException("The database header names an unknown text encoding.")
        };

        foreach (SqliteRow row in Rows(SqliteTable.Schema, cancellationToken)) {
            // Virtual tables have no page of their own.
            if (row.Text("type") == "table" && row.Text("name") is { } name && row.Text("sql") is { } sql && row.Integer("rootpage") is > 0 and <= uint.MaxValue and long root)
                _tables[name] = new SqliteTable(name, (uint)root, sql);
        }
    }

    internal Encoding Encoding { get; }

    internal IEnumerable<SqliteTable> Tables => _tables.Values;

    internal SqliteTable? Find(string table) => _tables.TryGetValue(table, out SqliteTable? found) ? found : null;

    /// <summary>Reads every row in key order.</summary>
    internal IEnumerable<SqliteRow> Rows(SqliteTable table, CancellationToken cancellationToken) {
        if (_pageCount == 0) yield break;
        // No page belongs to a tree twice, so this ends every loop and bounds the work by the size of the file.
        var seen = new BitArray(checked((int)_pageCount + 1));
        var path = new Stack<(TreePage Page, int Next)>();
        path.Push((Open(table, table.RootPage, seen), 0));
        long? previous = null;
        while (path.Count > 0) {
            (TreePage page, int next) = path.Pop();
            if (next == 0) cancellationToken.ThrowIfCancellationRequested();
            if (page.IsLeaf) {
                for (int index = 0; index < page.Count; index++) {
                    SqliteRow row = Row(table, page, index, seen);
                    if (table.HasRowId) {
                        if (previous >= row.RowId) throw Damaged(page.Number, "its rows are out of order");
                        previous = row.RowId;
                    }
                    yield return row;
                }
                continue;
            }
            if (next > page.Count) continue;
            // An interior page of a table without row ids holds a row between each two of its children.
            if (next > 0 && !table.HasRowId) yield return Row(table, page, next - 1, seen);
            path.Push((page, next + 1));
            if (path.Count >= DeepestTree) throw Damaged(page.Number, "its tree is too deep");
            path.Push((Open(table, page.Child(next), seen), 0));
        }
    }

    /// <summary>Finds a row by its row id, or returns null.</summary>
    internal SqliteRow? Find(SqliteTable table, long rowId) {
        if (_pageCount == 0) return null;
        if (!table.HasRowId) throw new NotSupportedException($"The table '{table.Name}' has no row ids.");
        uint number = table.RootPage;
        for (int depth = 0; depth < DeepestTree; depth++) {
            TreePage page = Open(table, number, null);
            int low = 0, high = page.Count;
            while (low < high) {
                int middle = (low + high) / 2;
                if (page.Key(middle) < rowId) low = middle + 1;
                else high = middle;
            }
            if (page.IsLeaf) return low < page.Count && page.Key(low) == rowId ? Row(table, page, low, null) : null;
            number = page.Child(low);
        }
        throw Damaged(number, "its tree is too deep");
    }

    private TreePage Open(SqliteTable table, uint number, BitArray? seen) {
        byte[] bytes = Page(number, seen);
        int start = number == 1 ? 100 : 0, kind = bytes[start];
        if (kind != (table.HasRowId ? LeafTable : LeafIndex) && kind != (table.HasRowId ? InteriorTable : InteriorIndex))
            throw Damaged(number, "it isn't part of the table's tree");
        return new TreePage(number, bytes, _usable, start, kind is LeafTable or LeafIndex, table.HasRowId);
    }

    private SqliteRow Row(SqliteTable table, TreePage page, int index, BitArray? seen) {
        int position = page.Cell(index);
        if (!page.IsLeaf) position += 4;
        long size = page.Varint(ref position), rowId = table.HasRowId ? page.Varint(ref position) : 0;
        // A row can't be larger than the file that holds it.
        if (size < 0 || size > (long)_pageCount * _usable || size > int.MaxValue - 64) throw Damaged(page.Number, "a row has an impossible size");
        int largest = table.HasRowId ? _usable - 35 : (_usable - 12) * 64 / 255 - 23, local = (int)size;
        if (size > largest) {
            int smallest = (_usable - 12) * 32 / 255 - 23;
            long fitting = smallest + (size - smallest) % (_usable - 4);
            local = (int)(fitting <= largest ? fitting : smallest);
        }
        page.Use(position, size > largest ? local + 4 : local);
        var record = new byte[size];
        Buffer.BlockCopy(page.Bytes, position, record, 0, local);
        uint next = size > largest ? Number(page.Bytes, position + local) : 0;
        for (int filled = local; filled < record.Length;) {
            byte[] overflow = Page(next, seen);
            if (seen == null) Claim(next, table, rowId);
            int part = Math.Min(record.Length - filled, _usable - 4);
            Buffer.BlockCopy(overflow, 4, record, filled, part);
            filled += part;
            next = Number(overflow, 0);
        }
        return new SqliteRow(table, rowId, record, Encoding, page.Number);
    }

    private void Claim(uint number, SqliteTable table, long rowId) {
        lock (_owners) {
            if (!_owners.TryGetValue(number, out (uint Table, long Row) owner)) _owners[number] = (table.RootPage, rowId);
            else if (owner != (table.RootPage, rowId)) throw Damaged(number, "it is used twice");
        }
    }

    private byte[] Page(uint number, BitArray? seen) {
        if (number == 0 || number > _pageCount) throw Damaged(number, "it is outside the file");
        if (number == LockBytes / _pageSize + 1 || IsPointerPage(number)) throw Damaged(number, "it is reserved for other uses");
        if (seen != null) {
            if (seen[(int)number]) throw Damaged(number, "it is used twice");
            seen[(int)number] = true;
        }
        lock (_reading) {
            KeyValuePair<uint, byte[]> cached = _cache[number % _cache.Length];
            if (cached.Key == number) return cached.Value;
            var bytes = new byte[_pageSize];
            if (_logged.TryGetValue(number, out long position)) ReadAt(_log!, position, bytes, bytes.Length);
            else ReadAt(_file, (number - 1L) * _pageSize, bytes, bytes.Length);
            _cache[number % _cache.Length] = new KeyValuePair<uint, byte[]>(number, bytes);
            return bytes;
        }
    }

    // A database that can shrink itself keeps the parent of every page in these.
    private bool IsPointerPage(uint number) {
        if (!_hasPointerPages || number < 2) return false;
        uint distance = (uint)(_usable / 5 + 1), page = (number - 2) / distance * distance + 2;
        return number == (page == LockBytes / _pageSize + 1 ? page + 1 : page);
    }

    internal static uint Number(byte[] bytes, int position) =>
        (uint)(bytes[position] << 24 | bytes[position + 1] << 16 | bytes[position + 2] << 8 | bytes[position + 3]);

    internal static void ReadAt(Stream stream, long position, byte[] bytes, int count) {
        stream.Position = position;
        if (Fill(stream, bytes, count) < count) throw new InvalidDataException("The database ends in the middle of a page.");
    }

    /// <summary>Reads up to <paramref name="count"/> bytes, fewer only at the end of the stream.</summary>
    internal static int Fill(Stream stream, byte[] bytes, int count) {
        int filled = 0;
        while (filled < count) {
            int read = stream.Read(bytes, filled, count - filled);
            if (read == 0) break;
            filled += read;
        }
        return filled;
    }

    internal static InvalidDataException Damaged(uint page, string reason) => new($"The database is damaged at page {page}: {reason}.");

    public void Dispose() {
        _file.Dispose();
        _log?.Dispose();
    }

    /// <summary>One page of a table's tree.</summary>
    private sealed class TreePage {
        private readonly int _usable, _cells;
        private readonly uint _last;
        private int _used;

        internal TreePage(uint number, byte[] bytes, int usable, int start, bool isLeaf, bool hasRowId) {
            (Number, Bytes, _usable, IsLeaf, HasRowId) = (number, bytes, usable, isLeaf, hasRowId);
            Count = bytes[start + 3] << 8 | bytes[start + 4];
            _cells = start + (isLeaf ? 8 : 12);
            if (_cells + Count * 2 > usable) throw Damaged(number, "it lists more rows than it can hold");
            if (!isLeaf) _last = SqliteDatabase.Number(bytes, start + 8);
        }

        internal uint Number { get; }
        internal byte[] Bytes { get; }
        internal bool IsLeaf { get; }
        private bool HasRowId { get; }
        internal int Count { get; }

        internal int Cell(int index) {
            int position = Bytes[_cells + index * 2] << 8 | Bytes[_cells + index * 2 + 1];
            return position >= _cells + Count * 2 && position + 4 <= _usable ? position : throw Damaged(Number, "a row lies outside of it");
        }

        internal uint Child(int index) => index == Count ? _last : SqliteDatabase.Number(Bytes, Cell(index));

        internal long Key(int index) {
            int position = Cell(index);
            if (IsLeaf) Varint(ref position);
            else position += 4;
            return Varint(ref position);
        }

        internal long Varint(ref int position) {
            long value = 0;
            for (int index = 0; index < 9; index++) {
                if (position >= _usable) throw Damaged(Number, "a row lies outside of it");
                byte part = Bytes[position++];
                if (index == 8) return value << 8 | part;
                value = value << 7 | (long)(part & 0x7F);
                if (part < 0x80) break;
            }
            return value;
        }

        /// <summary>Counts the space of a row. Rows that share their bytes would let a small file hold endless data.</summary>
        internal void Use(int position, int length) {
            _used += length;
            if (position + length > _usable || _used > _usable) throw Damaged(Number, "a row lies outside of it");
        }
    }
}
