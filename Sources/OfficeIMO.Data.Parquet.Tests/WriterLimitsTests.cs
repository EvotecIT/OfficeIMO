using OfficeIMO.Data.Parquet;

namespace OfficeIMO.Tests;

public sealed class WriterLimitsTests {
    public static TheoryData<long[], int> DeltaPagesOverThePageLimit() {
        // A large jump early in the chunk makes a few-value page's padded delta miniblock larger than its PLAIN values,
        // while the whole chunk is still far smaller delta-encoded.
        var jump = new long[1002];
        jump[1] = 1L << 60;
        for (int i = 3; i < jump.Length; i++) jump[i] = i - 3;
        var extreme = new long[1000];
        extreme[2] = long.MaxValue;
        var alternating = new long[10_000];
        for (int i = 0; i < 128; i += 2) alternating[i + 1] = 1L << 62;
        return new TheoryData<long[], int> { { jump, 64 }, { extreme, 40 }, { alternating, 700 } };
    }

    [Theory]
    [MemberData(nameof(DeltaPagesOverThePageLimit))]
    public void WritesAPagePlainWhenItsDeltaEncodingWouldPassThePageLimit(long[] values, int maxPageBytes) {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int64, false) };
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema,
                   new ParquetWriteOptions { DictionaryEncoding = false, MaxPageBytes = maxPageBytes, Compression = ParquetCompression.Uncompressed }))
            writer.WriteColumn(values);

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file);
        Assert.Equal(values, reader.ReadColumn<long>(0, 0).Values.ToArray());
    }

    [Fact]
    public void WritesNarrowIntegersByTheirOwnElementType() {
        var schema = new[] {
            ParquetField.Primitive("u8", ParquetType.UInt8), ParquetField.Primitive("u16", ParquetType.UInt16),
            ParquetField.Primitive("i8", ParquetType.Int8), ParquetField.Primitive("i16", ParquetType.Int16)
        };
        byte[] u8 = { 255, 0, 128 };
        ushort[] u16 = { 65535, 0, 32768 };
        sbyte[] i8 = { -1, sbyte.MinValue, sbyte.MaxValue };
        short[] i16 = { -1, short.MinValue, short.MaxValue };
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema)) {
            writer.WriteColumn(u8);
            writer.WriteColumn(u16);
            writer.WriteColumn(i8);
            writer.WriteColumn(i16);
        }

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file);
        Assert.Equal(u8, reader.ReadColumn<byte>(0, 0).Values.ToArray());
        Assert.Equal(u16, reader.ReadColumn<ushort>(0, 1).Values.ToArray());
        Assert.Equal(i8, reader.ReadColumn<sbyte>(0, 2).Values.ToArray());
        Assert.Equal(i16, reader.ReadColumn<short>(0, 3).Values.ToArray());
    }

    [Fact]
    public void AFailedColumnFileKeepsTheExistingFile() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int32, false) };
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Parquet." + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "ids.parquet");
        try {
            using (var writer = ParquetDocument.CreateColumns(path, schema)) writer.WriteColumn(new[] { 1, 2 });
            byte[] earlier = File.ReadAllBytes(path);

            using (var writer = ParquetDocument.CreateColumns(path, schema, new ParquetWriteOptions { MaxOutputBytes = 32 }))
                Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => writer.WriteColumn(Enumerable.Range(0, 10_000).ToArray())).LimitName);
            Assert.Throws<IOException>(() => ParquetDocument.CreateColumns(path, schema, new ParquetWriteOptions { FileConflict = OfficeFileConflictPolicy.Fail }));

            Assert.Equal(earlier, File.ReadAllBytes(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void RejectsAColumnLongerThanTheRowGroupBeforeWritingIt() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int32, false) };
        using var file = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(file, schema, new ParquetWriteOptions { RowsPerGroup = 10 })) {
            Assert.Throws<ArgumentException>(() => writer.WriteColumn(Enumerable.Range(0, 11).ToArray()));
            writer.WriteColumn(Enumerable.Range(0, 10).ToArray());
        }

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file, new ParquetReadOptions { MaxRowsPerGroup = 10 });
        Assert.Equal(Enumerable.Range(0, 10), reader.ReadColumn<int>(0, 0).Values.ToArray());
    }

    [Fact]
    public void StartsTheNextRowGroupWithARowThatWouldPassTheBufferLimit() {
        var schema = new[] { ParquetField.Primitive("blob", ParquetType.Binary, false) };
        var options = new ParquetWriteOptions { MaxBufferedBytes = 100, RowGroupBytes = 100 };
        var rows = new[] { new byte[55], Enumerable.Repeat((byte)7, 55).ToArray() };
        using var file = new MemoryStream();
        ParquetDocument.Write(file, rows, schema, row => new object?[] { row }, options);

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file);
        Assert.Equal(2, reader.RowGroupCount);
        Assert.Equal(rows[0], reader.ReadColumn<byte[]>(0, 0).Values.Span[0]);
        Assert.Equal(rows[1], reader.ReadColumn<byte[]>(1, 0).Values.Span[0]);

        Assert.Throws<InvalidOperationException>(() => ParquetDocument.Write(new MemoryStream(), new[] { new byte[150] }, schema,
            row => new object?[] { row }, options));
    }

    [Fact]
    public void MovesARowWithASinglePassListToTheNextRowGroupWithItsValues() {
        var schema = new[] {
            ParquetField.Primitive("blob", ParquetType.Binary, false),
            ParquetField.List("ids", ParquetField.Primitive("element", ParquetType.Int32, false))
        };
        var options = new ParquetWriteOptions { MaxBufferedBytes = 200, RowGroupBytes = 200 };
        using var file = new MemoryStream();
        // Each row's list yields its items only on the first enumeration, like a sequence read from a stream.
        ParquetDocument.Write(file, new[] { 1, 2 }, schema, row => new object?[] { new byte[100], new SinglePass(row) }, options);

        file.Position = 0;
        using (var columns = ParquetDocument.OpenColumns(new MemoryStream(file.ToArray()))) Assert.Equal(2, columns.RowGroupCount);
        using var reader = ParquetDocument.Open(file);
        var lists = new List<object?>();
        while (reader.Read()) lists.Add(reader.GetValue(1));
        Assert.Equal(new object[] { new object[] { 1 }, new object[] { 2 } }, lists.Select(list => ((IEnumerable<object?>)list!).ToArray()));
    }

    [Fact]
    public void MovesARowFromASequentialAccessReaderWithoutReadingItsColumnsAgain() {
        var table = new System.Data.DataTable();
        table.Columns.Add("id", typeof(int));
        table.Columns.Add("blob", typeof(byte[]));
        table.Rows.Add(1, new byte[55]);
        table.Rows.Add(2, Enumerable.Repeat((byte)7, 55).ToArray());
        using var file = new MemoryStream();
        using (var source = new SequentialReader(table.CreateDataReader()))
            ParquetDocument.Write(file, source, options: new ParquetWriteOptions { MaxBufferedBytes = 100, RowGroupBytes = 100 });

        file.Position = 0;
        using var reader = ParquetDocument.OpenColumns(file);
        Assert.Equal(2, reader.RowGroupCount);
        Assert.Equal(2, reader.ReadColumn<int>(1, 0).Values.Span[0]);
        Assert.Equal(table.Rows[1][1], reader.ReadColumn<byte[]>(1, 1).Values.Span[0]);
    }

    [Fact]
    public void StartsTheNextRowGroupWithANestedRowThatWouldPassTheBufferLimit() {
        var schema = new[] { ParquetField.List("blobs", ParquetField.Primitive("element", ParquetType.Binary, false)) };
        var options = new ParquetWriteOptions { MaxBufferedBytes = 1024, RowGroupBytes = 1024 };
        var rows = new[] { new byte[600], Enumerable.Repeat((byte)7, 600).ToArray() };
        using var file = new MemoryStream();
        ParquetDocument.Write(file, rows, schema, row => new object?[] { new[] { row } }, options);

        file.Position = 0;
        using (var columns = ParquetDocument.OpenColumns(new MemoryStream(file.ToArray()))) Assert.Equal(2, columns.RowGroupCount);
        using var reader = ParquetDocument.Open(file);
        var read = new List<byte[]>();
        while (reader.Read()) read.Add((byte[])((IEnumerable<object?>)reader.GetValue(0)).Single()!);
        Assert.Equal(rows, read);
    }

    [Fact]
    public void WritesANullableColumnWhoseFirstRowGroupHasOnlyNulls() {
        var schema = new[] { ParquetField.Primitive("count", ParquetType.Int32) };
        int?[] rows = { null, null, 5, 6 };
        using var file = new MemoryStream();
        ParquetDocument.Write(file, rows, schema, row => new object?[] { row }, new ParquetWriteOptions { RowsPerGroup = 2 });

        file.Position = 0;
        using var reader = ParquetDocument.Open(file);
        var read = new List<int?>();
        while (reader.Read()) read.Add(reader.IsDBNull(0) ? null : reader.GetInt32(0));
        Assert.Equal(rows, read);
    }

    [Fact]
    public void ChecksTheBufferLimitWhileConvertingAColumn() {
        var schema = new[] { ParquetField.Primitive("label", ParquetType.String, false) };
        using var file = new MemoryStream();
        using var writer = ParquetDocument.CreateColumns(file, schema, new ParquetWriteOptions { MaxBufferedBytes = 64 * 1024 });
        Assert.Throws<InvalidOperationException>(() => writer.WriteColumn(Enumerable.Repeat(new string('x', 1024), 100).ToArray()));
        // Nothing was written, so the file can still take a column that fits.
        writer.WriteColumn(new[] { "fits" });
    }

    [Fact]
    public void StopsWritingAColumnWhenItsOwnTokenIsCancelled() {
        var schema = new[] { ParquetField.Primitive("id", ParquetType.Int64, false) };
        using var cancellation = new CancellationTokenSource();
        using var file = new CancellingStream(cancellation);
        using var writer = ParquetDocument.CreateColumns(file, schema);
        file.Armed = true;
        Assert.Throws<OperationCanceledException>(() =>
            writer.WriteColumn(Enumerable.Range(0, 1000).Select(i => (long)i * 31).ToArray(), null, cancellation.Token));
    }

    // Cancels its source on the first write once armed, as a caller would while a write is under way.
    private sealed class CancellingStream(CancellationTokenSource cancellation) : MemoryStream {
        internal bool Armed { get; set; }

        public override void Write(byte[] buffer, int offset, int count) {
            if (Armed) cancellation.Cancel();
            base.Write(buffer, offset, count);
        }
    }

    private sealed class SinglePass(int value) : IEnumerable<int> {
        private bool _used;
        public IEnumerator<int> GetEnumerator() {
            bool first = !_used;
            _used = true;
            return (first ? new[] { value } : Array.Empty<int>()).AsEnumerable().GetEnumerator();
        }
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    // Reads each column of a row at most once and in order, as a reader opened with CommandBehavior.SequentialAccess does.
    private sealed class SequentialReader(System.Data.Common.DbDataReader inner) : System.Data.Common.DbDataReader {
        private int _last = -1;
        private int Next(int ordinal) {
            if (ordinal < _last) throw new InvalidOperationException($"Column {ordinal} was read after column {_last}.");
            _last = ordinal;
            return ordinal;
        }
        public override bool Read() {
            _last = -1;
            return inner.Read();
        }
        public override object GetValue(int ordinal) => inner.GetValue(Next(ordinal));
        public override bool IsDBNull(int ordinal) => inner.IsDBNull(Next(ordinal));
        public override int GetInt32(int ordinal) => inner.GetInt32(Next(ordinal));
        public override long GetInt64(int ordinal) => inner.GetInt64(Next(ordinal));
        public override double GetDouble(int ordinal) => inner.GetDouble(Next(ordinal));
        public override float GetFloat(int ordinal) => inner.GetFloat(Next(ordinal));
        public override bool GetBoolean(int ordinal) => inner.GetBoolean(Next(ordinal));
        public override string GetString(int ordinal) => inner.GetString(Next(ordinal));
        public override int FieldCount => inner.FieldCount;
        public override Type GetFieldType(int ordinal) => inner.GetFieldType(ordinal);
        public override string GetName(int ordinal) => inner.GetName(ordinal);
        public override int GetOrdinal(string name) => inner.GetOrdinal(name);
        public override string GetDataTypeName(int ordinal) => inner.GetDataTypeName(ordinal);
        public override object this[int ordinal] => GetValue(ordinal);
        public override object this[string name] => GetValue(GetOrdinal(name));
        public override int Depth => 0;
        public override bool HasRows => inner.HasRows;
        public override bool IsClosed => inner.IsClosed;
        public override int RecordsAffected => -1;
        public override bool NextResult() => false;
        public override byte GetByte(int ordinal) => throw new NotSupportedException();
        public override long GetBytes(int ordinal, long dataOffset, byte[]? buffer, int bufferOffset, int length) => throw new NotSupportedException();
        public override char GetChar(int ordinal) => throw new NotSupportedException();
        public override long GetChars(int ordinal, long dataOffset, char[]? buffer, int bufferOffset, int length) => throw new NotSupportedException();
        public override DateTime GetDateTime(int ordinal) => throw new NotSupportedException();
        public override decimal GetDecimal(int ordinal) => throw new NotSupportedException();
        public override Guid GetGuid(int ordinal) => throw new NotSupportedException();
        public override short GetInt16(int ordinal) => throw new NotSupportedException();
        public override int GetValues(object[] values) => throw new NotSupportedException();
        public override System.Collections.IEnumerator GetEnumerator() => throw new NotSupportedException();
    }
}
