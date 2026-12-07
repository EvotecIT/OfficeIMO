using System.Data.Common;

namespace OfficeIMO.Data.Parquet;

/// <summary>Writes the file layout: pages, column chunks, row groups and the footer.</summary>
internal sealed class ParquetWriter {
    private readonly Stream _destination;
    private readonly ParquetWriteOptions _options;
    private readonly CancellationToken _token;
    // The file's token, or the column writer's call token combined with it while that call writes its chunk.
    private CancellationToken _active;
    private readonly ParquetField[] _fields;
    private readonly List<Compact> _groups = new();
    private Compact[]? _chunks;
    private long _groupStart;
    private long _groupUncompressed;
    private int[]? _snappyTable;
    private int[] _levels = Array.Empty<int>();
    private int[] _indices = Array.Empty<int>();
    private long[] _numbers = Array.Empty<long>();
    // Page, compression and dictionary buffers are reused across pages and column chunks.
    private readonly MemoryStream _page = new();
    private readonly MemoryStream _stored = new();
    private readonly MemoryStream _delta = new();
    private readonly DictionaryScratch _dictionary = new();
    private long _position;
    private long _rows;

    private ParquetWriter(Stream destination, ParquetField[] fields, ParquetWriteOptions options, CancellationToken token) {
        _destination = destination;
        _options = options;
        _token = token;
        _active = token;
        _fields = fields;
        (Roots, Leaves) = Footer.BuildSchema(fields);
    }

    internal SchemaNode[] Roots { get; }
    internal SchemaNode[] Leaves { get; }
    internal ParquetWriteOptions Options => _options;
    internal CancellationToken Token => _token;

    /// <summary>Validates the destination and options and writes the leading magic bytes.</summary>
    internal static ParquetWriter Start(Stream destination, ParquetField[] fields, ParquetWriteOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(fields);
        if (!destination.CanWrite || (destination.CanSeek && (destination.Position != 0 || destination.Length != 0)))
            throw new ArgumentException("Parquet writing requires an empty, writable stream at its beginning.", nameof(destination));
        options = options == null ? new ParquetWriteOptions() : new ParquetWriteOptions {
            RowsPerGroup = options.RowsPerGroup, RowGroupBytes = options.RowGroupBytes, Compression = options.Compression,
            UseDictionary = options.UseDictionary, UseDeltaEncoding = options.UseDeltaEncoding,
            MaxPageBytes = options.MaxPageBytes, MaxBufferedBytes = options.MaxBufferedBytes, MaxRowGroups = options.MaxRowGroups,
            MaxFooterBytes = options.MaxFooterBytes, MaxMetadataItems = options.MaxMetadataItems
        };
        if (options.RowsPerGroup <= 0 || options.RowGroupBytes <= 0 || options.MaxPageBytes <= 0 || options.MaxBufferedBytes <= 0
            || options.MaxRowGroups <= 0 || options.MaxFooterBytes <= 0 || options.MaxMetadataItems <= 0 || !Enum.IsDefined(typeof(ParquetCompression), options.Compression))
            throw new ArgumentOutOfRangeException(nameof(options));

        var writer = new ParquetWriter(destination, fields.Select(field => field.Writable()).ToArray(), options, token);
        writer.Emit(Footer.Magic);
        return writer;
    }

    internal static void Write(Stream destination, ParquetField[] fields, IEnumerable<IReadOnlyList<object?>> rows,
        ParquetWriteOptions? options, CancellationToken token) {
        var rowWriter = new RowWriter(Start(destination, fields, options, token));
        using (var input = rows.GetEnumerator()) {
            while (true) {
                token.ThrowIfCancellationRequested();
                if (!input.MoveNext()) break;
                rowWriter.Append(input.Current);
            }
        }
        rowWriter.Finish();
    }

    internal static void Write(Stream destination, ParquetField[] fields, DbDataReader source, ParquetWriteOptions? options, CancellationToken token) {
        var rowWriter = new RowWriter(Start(destination, fields, options, token));
        rowWriter.AppendAll(source);
        rowWriter.Finish();
    }

    internal bool GroupOpen => _chunks != null;

    internal void BeginGroup() {
        if (_groups.Count == _options.MaxRowGroups) throw new InvalidOperationException("The Parquet row-group limit was exceeded.");
        _chunks = new Compact[Leaves.Length];
        _groupStart = _position;
        _groupUncompressed = 0;
    }

    internal void WriteChunk(ColumnBuffer chunk) {
        _chunks![chunk.Leaf.LeafIndex] = WriteColumn(chunk, out long uncompressed);
        _groupUncompressed += uncompressed;
    }

    /// <summary>Writes a chunk while also observing a token given for this call only.</summary>
    internal void WriteChunk(ColumnBuffer chunk, CancellationToken token) {
        _active = token;
        try {
            WriteChunk(chunk);
        } finally {
            _active = _token;
        }
    }

    internal void EndGroup(long rows) {
        _groups.Add(new Compact().PutList(1, CompactType.Struct, _chunks!).Put(2, _groupUncompressed).Put(3, rows)
            .Put(5, _groupStart).Put(6, _position - _groupStart));
        _rows += rows;
        _chunks = null;
    }

    private Compact WriteColumn(ColumnBuffer chunk, out long uncompressed) {
        SchemaNode leaf = chunk.Leaf;
        ParquetField field = leaf.Field;
        long start = _position;
        uncompressed = 0;
        long? dictionaryOffset = null;
        // Integer columns try delta first, so a dictionary must beat both PLAIN and delta to be used.
        long delta = DeltaLength(chunk);
        ChunkDictionary? dictionary = _options.UseDictionary && chunk.Physical != 0
            ? ChunkDictionary.Build(chunk, _options.MaxPageBytes, delta, _dictionary, _active) : null;
        if (dictionary != null) {
            dictionaryOffset = _position;
            uncompressed += WritePage(2, dictionary.Page, dictionary.PageLength, 7, new Compact().Put(1, dictionary.Count).Put(2, 0));
        }

        bool wholeDelta = dictionary == null && delta < long.MaxValue;
        int encoding = dictionary != null ? 8 : wholeDelta ? 5 : 0;
        bool plainPages = false;

        long dataOffset = _position;
        int offset = 0, value = 0;
        while (offset < chunk.Slots) {
            bool indexed = dictionary != null && value < dictionary.Covered;
            int end = PageEnd(chunk, offset, value, indexed ? dictionary!.Covered : int.MaxValue, out int present, out long estimate);
            int count = end - offset;
            MemoryStream page = _page;
            page.SetLength(0);
            // The estimate bounds the page, so the reused buffer grows at most once per page.
            if (page.Capacity < estimate) page.Capacity = (int)Math.Min(estimate, int.MaxValue);
            if (leaf.Repetition > 0) Encodings.WriteLevels(page, PageLevels(chunk.Repetitions!, offset, count), count, leaf.Repetition);
            if (leaf.Definition > 0) Encodings.WriteLevels(page, PageLevels(chunk.Definitions!, offset, count), count, leaf.Definition);
            // Values past the dictionary's coverage are written PLAIN.
            int pageEncoding = indexed ? 8 : dictionary != null ? 0 : encoding;
            if (indexed) {
                WriteIndices(page, dictionary!, chunk, value, present);
            } else if (!wholeDelta) {
                PlainValues.Write(page, chunk, value, present, _active);
            } else if (offset == 0 && end == chunk.Slots) {
                page.Write(_delta.GetBuffer(), 0, (int)_delta.Length);
            } else if (!TryWriteDelta(page, chunk, value, present)) {
                // Pages are sized for PLAIN values; a page whose delta encoding is larger, or over the page limit,
                // is written PLAIN instead.
                PlainValues.Write(page, chunk, value, present, _active);
                pageEncoding = 0;
                plainPages = true;
            }
            uncompressed += WritePage(0, page.GetBuffer(), (int)page.Length, 5,
                new Compact().Put(1, count).Put(2, pageEncoding).Put(3, 3).Put(4, 3));
            offset = end;
            value += present;
        }

        var metadata = new Compact().Put(1, field.Physical)
            .PutList(2, CompactType.I32, encoding switch {
                8 => new object[] { 0L, 3L, 8L },
                5 => plainPages ? new object[] { 0L, 3L, 5L } : new object[] { 3L, 5L },
                _ => new object[] { 0L, 3L }
            })
            .PutList(3, CompactType.Binary, leaf.Path.Select(Wire.Utf8.GetBytes).ToArray()).Put(4, (int)_options.Compression)
            .Put(5, (long)chunk.Slots).Put(6, uncompressed).Put(7, _position - start).Put(9, dataOffset)
            .Put(12, ColumnStatistics.Build(chunk, chunk.Slots - chunk.Count, _active));
        if (dictionaryOffset.HasValue) metadata.Put(11, dictionaryOffset.Value);
        return new Compact().Put(2, 0L).Put(3, metadata);
    }

    // Each slot is estimated at its levels plus eight bytes for a fixed value or the length-prefixed bytes.
    // A page ends before the present value at valueLimit, where a chunk's dictionary indices give way to PLAIN.
    private int PageEnd(ColumnBuffer chunk, int offset, int value, int valueLimit, out int present, out long estimate) {
        int end = offset;
        present = 0;
        estimate = 16;
        int levelBytes = (chunk.Leaf.Definition == 0 ? 0 : 2) + (chunk.Leaf.Repetition == 0 ? 0 : 2);
        bool bytes = chunk.Physical is 3 or 6 or 7;
        while (end < chunk.Slots) {
            bool has = chunk.IsPresent(end);
            if (has && value + present >= valueLimit) break;
            long size = levelBytes + (!has ? 0 : bytes ? 4L + chunk.Bytes![value + present].Length : 8);
            if (end > offset && estimate + size > _options.MaxPageBytes) break;
            estimate += size;
            if (has) present++;
            end++;
            if ((end & 4095) == 0) _active.ThrowIfCancellationRequested();
        }
        return end;
    }

    // The delta-encoded size of the whole chunk when it beats PLAIN, otherwise long.MaxValue; random full-range values
    // can cost more than PLAIN. The encoded chunk stays in _delta for a single-page chunk to reuse.
    private long DeltaLength(ColumnBuffer chunk) {
        // Only plain integer columns: some widely used readers reject delta-encoded dates, times, timestamps and decimals.
        if (!_options.UseDeltaEncoding || chunk.Leaf.Field.Type is not (ParquetType.Int32 or ParquetType.Int64) || chunk.Count == 0) return long.MaxValue;
        bool int32 = chunk.Physical == 1;
        _delta.SetLength(0);
        Encodings.WriteDelta(_delta, Numbers(chunk, 0, chunk.Count), chunk.Count, int32);
        return _delta.Length < (long)chunk.Count * (int32 ? 4 : 8) ? _delta.Length : long.MaxValue;
    }

    // Appends the page's values delta-encoded when that is smaller than PLAIN and keeps the page within its limit.
    private bool TryWriteDelta(MemoryStream page, ColumnBuffer chunk, int value, int present) {
        long levels = page.Length;
        Encodings.WriteDelta(page, Numbers(chunk, value, present), present, chunk.Physical == 1);
        long encoded = page.Length - levels;
        if (encoded < (long)present * (chunk.Physical == 1 ? 4 : 8) && page.Length <= _options.MaxPageBytes) return true;
        page.SetLength(levels);
        page.Position = levels;
        return false;
    }

    // Integer values from the given index as longs starting at zero; INT64 chunks starting at zero need no copy.
    private long[] Numbers(ColumnBuffer chunk, int start, int count) {
        if (chunk.Physical == 2 && start == 0) return chunk.Int64s!;
        if (_numbers.Length < count) _numbers = new long[count];
        if (chunk.Physical == 2) Array.Copy(chunk.Int64s!, start, _numbers, 0, count);
        else for (int i = 0; i < count; i++) _numbers[i] = chunk.Int32s![start + i];
        return _numbers;
    }

    private void WriteIndices(Stream output, ChunkDictionary dictionary, ColumnBuffer chunk, int value, int present) {
        if (_indices.Length < present) _indices = new int[present];
        dictionary.Indices(chunk, value, present, _indices, _active);
        int width = Encodings.Width(dictionary.Count - 1);
        output.WriteByte((byte)width);
        Encodings.WriteHybrid(output, _indices, present, width);
    }

    private int[] PageLevels(int[] levels, int offset, int count) {
        if (offset == 0) return levels;
        if (_levels.Length < count) _levels = new int[count];
        Array.Copy(levels, offset, _levels, 0, count);
        return _levels;
    }

    private long WritePage(int kind, byte[] raw, int length, int headerField, Compact details) {
        if (length > _options.MaxPageBytes) throw new InvalidOperationException("A Parquet page exceeds the configured write limit.");
        byte[] stored = raw;
        int storedLength = length;
        if (_options.Compression != ParquetCompression.Uncompressed) {
            if (_options.Compression == ParquetCompression.Snappy) {
                _snappyTable ??= new int[Snappy.TableSize];
                // Largest possible Snappy block: the length header, the bytes and one tag per 60-byte literal run.
                long bound = 32L + length + length / 6;
                if (_stored.Capacity < bound) _stored.Capacity = (int)Math.Min(bound, int.MaxValue);
            }
            PageCompression.Encode(raw, length, _options.Compression, _stored, _active, _snappyTable);
            stored = _stored.GetBuffer();
            storedLength = (int)_stored.Length;
        }
        var page = new Compact().Put(1, kind).Put(2, length).Put(3, storedLength).Put(headerField, details);
        int headerLength = EmitCompact(page);
        Emit(stored, storedLength);
        return headerLength + (long)length;
    }

    internal void WriteFooter() {
        var schema = new[] { new Compact().Put(4, "schema").Put(5, _fields.Length) }.Concat(_fields.SelectMany(Schema.Encode)).ToArray();
        var orders = Leaves.Select(_ => new Compact().Put(1, new Compact())).ToArray();
        var metadata = new Compact().Put(1, 1).PutList(2, CompactType.Struct, schema).Put(3, _rows)
            .PutList(4, CompactType.Struct, _groups.ToArray()).Put(6, "OfficeIMO.Data.Parquet").PutList(7, CompactType.Struct, orders);
        int length = EmitCompact(metadata, _options.MaxFooterBytes, _options.MaxMetadataItems);
        using var trailer = new MemoryStream(8);
        Wire.WriteUInt(trailer, (uint)length, 4);
        trailer.Write(Footer.Magic, 0, Footer.Magic.Length);
        Emit(trailer.GetBuffer(), (int)trailer.Length);
    }

    private int EmitCompact(Compact metadata, int byteLimit = 64 * 1024, int itemLimit = 4096) {
        using var buffer = new MetadataBuffer(byteLimit);
        metadata.Write(buffer, itemLimit, _active);
        Emit(buffer.GetBuffer(), (int)buffer.Length);
        return (int)buffer.Length;
    }

    private sealed class MetadataBuffer : MemoryStream {
        private readonly int _limit;

        internal MetadataBuffer(int limit) => _limit = limit;

        public override void WriteByte(byte value) {
            CheckLength(1);
            base.WriteByte(value);
        }

        public override void Write(byte[] buffer, int offset, int count) {
            CheckLength(count);
            base.Write(buffer, offset, count);
        }

        private void CheckLength(int count) {
            if (count > _limit - Position) throw new InvalidOperationException("The Parquet metadata byte limit is exceeded.");
        }
    }

    private void Emit(byte[] bytes) => Emit(bytes, bytes.Length);

    private void Emit(byte[] bytes, int length) {
        for (int offset = 0; offset < length;) {
            _active.ThrowIfCancellationRequested();
            int count = Math.Min(65536, length - offset);
            _destination.Write(bytes, offset, count);
            _position += count;
            offset += count;
        }
    }
}
