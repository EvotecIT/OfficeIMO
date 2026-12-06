namespace OfficeIMO.Data.Parquet;

internal sealed class ParquetWriter {
    private readonly Stream _destination;
    private readonly ParquetWriteOptions _options;
    private readonly CancellationToken _token;
    private readonly SchemaNode[] _roots;
    private readonly SchemaNode[] _leaves;
    private readonly List<Compact> _groups = new();
    private readonly List<Cell>[] _columns;
    private DecodeBudget _budget;
    private int[]? _snappyTable;
    private int[] _levels = Array.Empty<int>();
    private long _position;
    private long _rows;
    private int _groupRows;

    private ParquetWriter(Stream destination, ParquetField[] schema, ParquetWriteOptions options, CancellationToken token) {
        _destination = destination;
        _options = options;
        _token = token;
        (_roots, _leaves) = Footer.BuildSchema(schema);
        _columns = _leaves.Select(_ => new List<Cell>()).ToArray();
        _budget = new DecodeBudget(options.MaxBufferedBytes);
    }

    internal static void Write(Stream destination, ParquetField[] fields, IEnumerable<IReadOnlyList<object?>> rows,
        ParquetWriteOptions? options, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite || (destination.CanSeek && (destination.Position != 0 || destination.Length != 0)))
            throw new ArgumentException("Parquet writing requires an empty, writable stream at its beginning.", nameof(destination));
        options = options == null ? new ParquetWriteOptions() : new ParquetWriteOptions {
            RowsPerGroup = options.RowsPerGroup, Compression = options.Compression, UseDictionary = options.UseDictionary,
            UseDeltaEncoding = options.UseDeltaEncoding,
            MaxPageBytes = options.MaxPageBytes, MaxBufferedBytes = options.MaxBufferedBytes, MaxRowGroups = options.MaxRowGroups,
            MaxFooterBytes = options.MaxFooterBytes, MaxMetadataItems = options.MaxMetadataItems
        };
        if (options.RowsPerGroup <= 0 || options.MaxPageBytes <= 0 || options.MaxBufferedBytes <= 0
            || options.MaxRowGroups <= 0 || options.MaxFooterBytes <= 0 || options.MaxMetadataItems <= 0 || !Enum.IsDefined(typeof(ParquetCompression), options.Compression))
            throw new ArgumentOutOfRangeException(nameof(options));

        var writer = new ParquetWriter(destination, fields, options, token);
        writer.Emit(Footer.Magic);
        using (var input = rows.GetEnumerator()) {
            while (true) {
                token.ThrowIfCancellationRequested();
                if (!input.MoveNext()) break;
                writer.Append(input.Current);
            }
        }
        writer.FlushGroup();
        writer.WriteFooter(fields);
    }

    private void Append(IReadOnlyList<object?> row) {
        if (row.Count != _roots.Length) throw new ArgumentException("A row does not match the schema width.", nameof(row));
        for (int i = 0; i < row.Count; i++) NestedRows.Write(_roots[i], row[i], 0, _columns, _budget, _token);
        _groupRows++;
        if (_groupRows == _options.RowsPerGroup) FlushGroup();
    }

    private void FlushGroup() {
        if (_groupRows == 0) return;
        if (_groups.Count == _options.MaxRowGroups) throw new InvalidOperationException("The Parquet row-group limit was exceeded.");
        long start = _position;
        long totalUncompressed = 0;
        var chunks = new Compact[_leaves.Length];
        for (int i = 0; i < _leaves.Length; i++) {
            var cells = _columns[i];
            chunks[i] = WriteColumn(_leaves[i], cells, out long uncompressed);
            totalUncompressed += uncompressed;
            cells.Clear();
        }
        _groups.Add(new Compact().PutList(1, CompactType.Struct, chunks).Put(2, totalUncompressed).Put(3, (long)_groupRows)
            .Put(5, start).Put(6, _position - start));
        _rows += _groupRows;
        _groupRows = 0;
        _budget = new DecodeBudget(_options.MaxBufferedBytes);
    }

    private Compact WriteColumn(SchemaNode leaf, List<Cell> cells, out long uncompressed) {
        long start = _position;
        uncompressed = 0;
        long? dictionaryOffset = null;
        var values = cells.Where(cell => cell.Value != null).Select(cell => cell.Value!).ToArray();
        ColumnDictionary? dictionary = _options.UseDictionary && leaf.Field.Physical != 0
            ? ColumnDictionary.Build(leaf.Field, values, _options.MaxPageBytes, _token) : null;
        if (dictionary != null) {
            dictionaryOffset = _position;
            uncompressed += WritePage(2, dictionary.Page, 7, new Compact().Put(1, dictionary.Count).Put(2, 0));
        }

        byte[]? wholeDelta = dictionary == null ? DeltaIfSmaller(leaf.Field, values) : null;
        int encoding = dictionary != null ? 8 : wholeDelta != null ? 5 : 0;

        long dataOffset = _position;
        int offset = 0;
        while (offset < cells.Count) {
            int end = PageEnd(leaf, cells, offset);
            int count = end - offset;
            using var page = new MemoryStream();
            if (leaf.Repetition > 0) Encodings.WriteLevels(page, PageLevels(cells, offset, count, repetition: true), count, leaf.Repetition);
            if (leaf.Definition > 0) Encodings.WriteLevels(page, PageLevels(cells, offset, count, repetition: false), count, leaf.Definition);
            if (dictionary != null) dictionary.WriteIndices(page, cells, offset, count, _token);
            else if (wholeDelta != null && offset == 0 && end == cells.Count) page.Write(wholeDelta, 0, wholeDelta.Length);
            else if (wholeDelta != null) WriteDeltaPage(page, leaf.Field, cells, offset, count);
            else WritePlainPage(page, leaf.Field, cells, offset, count);
            uncompressed += WritePage(0, page.ToArray(), 5,
                new Compact().Put(1, count).Put(2, encoding).Put(3, 3).Put(4, 3));
            offset = end;
        }

        var metadata = new Compact().Put(1, leaf.Field.Physical)
            .PutList(2, CompactType.I32, encoding switch {
                8 => new object[] { 0L, 3L, 8L },
                5 => new object[] { 3L, 5L },
                _ => new object[] { 0L, 3L }
            })
            .PutList(3, CompactType.Binary, leaf.Path.Select(Wire.Utf8.GetBytes).ToArray()).Put(4, (int)_options.Compression)
            .Put(5, (long)cells.Count).Put(6, uncompressed).Put(7, _position - start).Put(9, dataOffset)
            .Put(12, ColumnStatistics.Build(leaf.Field, values, cells.Count - values.Length, _token));
        if (dictionaryOffset.HasValue) metadata.Put(11, dictionaryOffset.Value);
        return new Compact().Put(2, 0L).Put(3, metadata);
    }

    private int PageEnd(SchemaNode leaf, List<Cell> cells, int offset) {
        int end = offset;
        long estimate = 16;
        int levelBytes = (leaf.Definition == 0 ? 0 : 2) + (leaf.Repetition == 0 ? 0 : 2);
        while (end < cells.Count) {
            object? value = cells[end].Value;
            long bytes = levelBytes + (value is byte[] data ? 4L + data.Length : value == null ? 0 : 8);
            if (end > offset && estimate + bytes > _options.MaxPageBytes) break;
            estimate += bytes;
            end++;
            if ((end & 4095) == 0) _token.ThrowIfCancellationRequested();
        }
        return end;
    }

    // Delta encoding is used only when it beats PLAIN for the whole chunk; random full-range values can cost more.
    private byte[]? DeltaIfSmaller(ParquetField field, object[] values) {
        // Only plain integer columns: some widely used readers reject delta-encoded dates, times, timestamps and decimals.
        if (!_options.UseDeltaEncoding || field.Type is not (ParquetType.Int32 or ParquetType.Int64) || values.Length == 0) return null;
        bool int32 = field.Physical == 1;
        var numbers = new long[values.Length];
        for (int i = 0; i < values.Length; i++) numbers[i] = int32 ? (int)values[i] : (long)values[i];
        using var encoded = new MemoryStream();
        Encodings.WriteDelta(encoded, numbers, numbers.Length, int32);
        return encoded.Length < (long)values.Length * (int32 ? 4 : 8) ? encoded.ToArray() : null;
    }

    private void WriteDeltaPage(Stream output, ParquetField field, List<Cell> cells, int offset, int count) {
        bool int32 = field.Physical == 1;
        var numbers = new long[count];
        int present = 0;
        for (int i = 0; i < count; i++) {
            if ((i & 4095) == 0) _token.ThrowIfCancellationRequested();
            if (cells[offset + i].Value is object value) numbers[present++] = int32 ? (int)value : (long)value;
        }
        Encodings.WriteDelta(output, numbers, present, int32);
    }

    private int[] PageLevels(List<Cell> cells, int offset, int count, bool repetition) {
        if (_levels.Length < count) _levels = new int[count];
        for (int i = 0; i < count; i++) {
            Cell cell = cells[offset + i];
            _levels[i] = repetition ? cell.Repetition : cell.Definition;
        }
        return _levels;
    }

    private void WritePlainPage(Stream output, ParquetField field, List<Cell> cells, int offset, int count) {
        int packed = 0, bit = 0;
        for (int index = 0; index < count; index++) {
            if ((index & 4095) == 0) _token.ThrowIfCancellationRequested();
            if (cells[offset + index].Value is not object value) continue;
            if (field.Physical != 0) {
                Encodings.WritePlain(output, field, value);
                continue;
            }
            if ((bool)value) packed |= 1 << bit;
            if (++bit == 8) {
                output.WriteByte((byte)packed);
                packed = bit = 0;
            }
        }
        if (bit > 0) output.WriteByte((byte)packed);
    }

    private long WritePage(int kind, byte[] raw, int headerField, Compact details) {
        if (raw.Length > _options.MaxPageBytes) throw new InvalidOperationException("A Parquet page exceeds the configured write limit.");
        if (_options.Compression == ParquetCompression.Snappy) _snappyTable ??= new int[Snappy.TableSize];
        byte[] stored = PageCompression.Encode(raw, _options.Compression, _token, _snappyTable);
        var page = new Compact().Put(1, kind).Put(2, raw.Length).Put(3, stored.Length).Put(headerField, details);
        int headerLength = EmitCompact(page);
        Emit(stored);
        return headerLength + (long)raw.Length;
    }

    private void WriteFooter(ParquetField[] fields) {
        var schema = new[] { new Compact().Put(4, "schema").Put(5, fields.Length) }.Concat(fields.SelectMany(Schema.Encode)).ToArray();
        var orders = _leaves.Select(_ => new Compact().Put(1, new Compact())).ToArray();
        var metadata = new Compact().Put(1, 1).PutList(2, CompactType.Struct, schema).Put(3, _rows)
            .PutList(4, CompactType.Struct, _groups.ToArray()).Put(6, "OfficeIMO.Data.Parquet").PutList(7, CompactType.Struct, orders);
        int length = EmitCompact(metadata, _options.MaxFooterBytes, _options.MaxMetadataItems);
        using var trailer = new MemoryStream(8);
        Wire.WriteUInt(trailer, (uint)length, 4);
        trailer.Write(Footer.Magic, 0, Footer.Magic.Length);
        Emit(trailer.ToArray());
    }

    private int EmitCompact(Compact metadata, int byteLimit = 64 * 1024, int itemLimit = 4096) {
        using var buffer = new MetadataBuffer(byteLimit);
        metadata.Write(buffer, itemLimit, _token);
        byte[] bytes = buffer.ToArray();
        Emit(bytes);
        return bytes.Length;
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

    private void Emit(byte[] bytes) {
        for (int offset = 0; offset < bytes.Length;) {
            _token.ThrowIfCancellationRequested();
            int count = Math.Min(65536, bytes.Length - offset);
            _destination.Write(bytes, offset, count);
            _position += count;
            offset += count;
        }
    }
}
