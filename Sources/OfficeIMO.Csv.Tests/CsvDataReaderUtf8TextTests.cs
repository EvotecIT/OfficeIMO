#if NET8_0_OR_GREATER
using System.Data.Common;
using System.Globalization;
using System.Text;
using OfficeIMO.Csv;
using OfficeIMO.Data;
using Xunit;

namespace OfficeIMO.Csv.Tests;

public sealed class CsvDataReaderUtf8TextTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BorrowedTextHonorsPreambleCurrentPositionAndCallerOwnership(bool preamble) {
        byte[] prefix = Encoding.UTF8.GetBytes("ignored prefix");
        byte[] payload = (preamble ? Encoding.UTF8.GetPreamble() : Array.Empty<byte>())
            .Concat(Encoding.UTF8.GetBytes("Name,Empty\nZażółć 😀,\nnext,last\n")).ToArray();
        using var stream = new MemoryStream(prefix.Concat(payload).ToArray());
        stream.Position = prefix.Length;
        using (DbDataReader reader = CsvDocument.OpenReader(stream,
            options: new CsvLoadOptions { MaxInputBytes = payload.Length })) {
            Assert.Equal("Name", reader.GetName(0));
            Assert.True(reader.Read());
            Assert.True(reader.TryGetUtf8Text(0, out var text));
            Assert.Equal("Zażółć 😀", Encoding.UTF8.GetString(text));
            Assert.Equal("Zażółć 😀", reader.GetString(0));
            Assert.True(reader.TryGetUtf8Text(1, out var empty));
            Assert.True(empty.IsEmpty);
            Assert.True(reader.Read());
            Assert.True(reader.TryGetUtf8Text(0, out var next));
            Assert.Equal("next", Encoding.UTF8.GetString(next));
            Assert.False(reader.Read());
        }
        Assert.True(stream.CanRead);
    }

    [Fact]
    public void BorrowedTextValidatesCursorAndDistinguishesMissingFields() {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("A,B\nfirst\n"));
        using var reader = CsvDocument.OpenReader(stream);
        Assert.Throws<InvalidOperationException>(() => reader.TryGetUtf8Text(0, out _));
        Assert.True(reader.Read());
        Assert.True(reader.TryGetUtf8Text(0, out var first));
        Assert.Equal("first", Encoding.UTF8.GetString(first));
        Assert.False(reader.TryGetUtf8Text(1, out var missing));
        Assert.True(missing.IsEmpty);
        Assert.Equal(string.Empty, reader.GetString(1));
        Assert.Throws<IndexOutOfRangeException>(() => reader.TryGetUtf8Text(-1, out _));
        Assert.Throws<IndexOutOfRangeException>(() => reader.TryGetUtf8Text(2, out _));
        Assert.False(reader.Read());
        Assert.Throws<InvalidOperationException>(() => reader.TryGetUtf8Text(0, out _));
        reader.Close();
        Assert.Throws<InvalidOperationException>(() => reader.TryGetUtf8Text(0, out _));
    }

    [Fact]
    public void MalformedUtf8RemainsDecodedTextAndStrictDecoderStillRejectsIt() {
        byte[] data = Encoding.UTF8.GetBytes("Name\n").Concat(new byte[] { 0xC3, 0x28, 0x0A }).ToArray();
        using var stream = new MemoryStream(data);
        using var reader = CsvDocument.OpenReader(stream);
        Assert.True(reader.Read());
        Assert.False(reader.TryGetUtf8Text(0, out var text));
        Assert.True(text.IsEmpty);
        Assert.Equal("�(", reader.GetString(0));
        using var strictStream = new MemoryStream(data);
        using var strictReader = CsvDocument.OpenReader(strictStream,
            options: new CsvLoadOptions { Encoding = new UTF8Encoding(false, true) });
        Assert.Throws<DecoderFallbackException>(() => strictReader.Read());
    }

    [Fact]
    public void QuotedRecordKeepsNormalizedTextWithoutDisablingLaterUtf8Text() {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("Name\nplain\n\"a\"\"b\nend\"\nlast\n"));
        using var reader = CsvDocument.OpenReader(stream);
        Assert.True(reader.Read());
        Assert.True(reader.TryGetUtf8Text(0, out _));
        Assert.True(reader.Read());
        Assert.False(reader.TryGetUtf8Text(0, out _));
        Assert.Equal("a\"b\nend", reader.GetString(0));
        Assert.True(reader.Read());
        Assert.True(reader.TryGetUtf8Text(0, out var last));
        Assert.Equal("last"u8.ToArray(), last.ToArray());
        Assert.Equal("last", reader.GetString(0));
    }

    [Fact]
    public void QuotedFallbackCopiesUtf8ChunksAcrossRowsAndCharacterBoundaries() {
        string value = new string('a', 8191) + "🐢\"終";
        byte[] payload = Encoding.UTF8.GetBytes("Name\n\"" + value.Replace("\"", "\"\"") + "\"\nnext\n");
        using var stream = new MemoryStream(payload);
        using var reader = CsvDocument.OpenReader(stream);
        Assert.True(reader.Read());
        Assert.False(reader.TryGetUtf8Text(0, out _));
        byte[] expected = Encoding.UTF8.GetBytes(value);
        Assert.Equal(expected.Length, reader.GetUtf8Bytes(0, 0, null, 0, 0));
        byte[] actual = new byte[expected.Length];
        byte[] chunk = new byte[79];
        for (int offset = 0; offset < actual.Length; offset += chunk.Length) {
            int copied = (int)reader.GetUtf8Bytes(0, offset, chunk, 0, chunk.Length);
            Array.Copy(chunk, 0, actual, offset, copied);
        }
        Assert.Equal(expected, actual);
        Assert.True(reader.Read());
        Assert.Equal("next", reader.GetString(0));
        Assert.Equal(4, reader.GetUtf8Bytes(0, 0, chunk, 0, chunk.Length));
        Assert.Equal("next", Encoding.UTF8.GetString(chunk, 0, 4));
    }

    [Fact]
    public void Utf16PreambleUsesTextFallbackAndTrimBorrowsTrimmedText() {
        byte[] data = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes("Name\nZażółć\n")).ToArray();
        using var stream = new MemoryStream(data);
        using var reader = CsvDocument.OpenReader(stream);
        Assert.True(reader.Read());
        Assert.False(reader.TryGetUtf8Text(0, out _));
        Assert.Equal("Zażółć", reader.GetString(0));
        using var trimmedStream = new MemoryStream(Encoding.UTF8.GetBytes("Name\n  Ada  \n"));
        using var trimmed = CsvDocument.OpenReader(trimmedStream, options: new CsvLoadOptions { TrimWhitespace = true });
        Assert.True(trimmed.Read());
        Assert.True(trimmed.TryGetUtf8Text(0, out var trimmedText));
        Assert.Equal("Ada"u8.ToArray(), trimmedText.ToArray());
        Assert.Equal("Ada", trimmed.GetString(0));
    }

    [Fact]
    public void SchemaConverterAndNullMarkerDoNotExposeSourceBytes() {
        int calls = 0;
        CsvSchema schema = new CsvSchemaBuilder().Column("Name").AsString()
            .ConvertUsing(value => { calls++; return "mapped:" + value; }).Done().Build();
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("Name\nAda\n"));
        using var reader = CsvDocument.OpenReader(stream, options: new CsvLoadOptions { Schema = schema });
        Assert.True(reader.Read());
        int before = calls;
        Assert.False(reader.TryGetUtf8Text(0, out _));
        Assert.Equal(before, calls);
        Assert.Equal("mapped:Ada", reader.GetString(0));
        using var nullStream = new MemoryStream(Encoding.UTF8.GetBytes("Name\nNULL\n"));
        using var nullReader = CsvDocument.OpenReader(nullStream, options: new CsvLoadOptions { NullValue = "NULL" });
        Assert.True(nullReader.Read());
        Assert.False(nullReader.TryGetUtf8Text(0, out _));
        Assert.True(nullReader.IsDBNull(0));
    }

    [Fact]
    public void HeaderlessStreamRetainsFirstRowWidthAndCursorState() {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("first,1\nnext,2\n"));
        using var reader = CsvDocument.OpenReader(stream, options: new CsvLoadOptions { HasHeaderRow = false });
        Assert.Equal(2, reader.FieldCount);
        Assert.Equal("Column1", reader.GetName(0));
        Assert.True(reader.HasRows);
        Assert.Throws<InvalidOperationException>(() => reader.TryGetUtf8Text(0, out _));
        Assert.True(reader.Read());
        Assert.True(reader.TryGetUtf8Text(0, out var first));
        Assert.Equal("first", Encoding.UTF8.GetString(first));
        Assert.Equal(1, reader.GetInt32(1));
        Assert.True(reader.Read());
        Assert.Equal("next", reader.GetString(0));
        Assert.Equal(2, reader.GetInt32(1));
        Assert.False(reader.Read());
        using var emptyStream = new MemoryStream();
        using var empty = CsvDocument.OpenReader(emptyStream, options: new CsvLoadOptions { HasHeaderRow = false });
        Assert.Equal(0, empty.FieldCount);
        Assert.False(empty.HasRows);
        Assert.False(empty.Read());
    }

    [Fact]
    public void HeaderlessStreamingKeepsWidthLimitsAndCancellation() {
        using var strictStream = new MemoryStream(Encoding.UTF8.GetBytes("first,1\nnext\n"));
        using var strict = CsvDocument.OpenReader(strictStream,
            options: new CsvLoadOptions {
            HasHeaderRow = false, ColumnCountMismatchPolicy = CsvColumnCountMismatchPolicy.Strict,
        });
        Assert.True(strict.Read());
        Assert.Throws<CsvException>(() => strict.Read());
        using var boundedStream = new MemoryStream(Encoding.UTF8.GetBytes("first,1\n"));
        Assert.Throws<OfficeLimitExceededException>(() => CsvDocument.OpenReader(boundedStream,
            options: new CsvLoadOptions { HasHeaderRow = false, MaxInputBytes = 2 }));
        Assert.True(boundedStream.CanRead);
        using var fieldStream = new MemoryStream(Encoding.UTF8.GetBytes("Name\nlongvalue\n"));
        using var fieldReader = CsvDocument.OpenReader(fieldStream, options: new CsvLoadOptions { MaxFieldLength = 4 });
        Assert.Throws<OfficeLimitExceededException>(() => fieldReader.Read());
        using var cancellation = new CancellationTokenSource();
        using var canceledStream = new MemoryStream(Encoding.UTF8.GetBytes("first,1\nnext,2\n"));
        using var canceled = CsvDocument.OpenReader(canceledStream,
            options: new CsvLoadOptions { HasHeaderRow = false }, cancellationToken: cancellation.Token);
        cancellation.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => canceled.Read());
        Assert.True(canceledStream.CanRead);
    }
    [Fact]
    public void ParallelMappingRetainsUtf8ValuesAcrossRefillsAndTextFallback() {
        const int count = 2053;
        var names = new string[count];
        var money = new decimal[count];
        var text = new StringBuilder("Id,Money,Name\n");
        string padding = new string('x', 700);
        for (int row = 0; row < count; row++) {
            names[row] = "Zażółć 🙂-" + row + "-" + padding;
            if (row == 1027) names[row] += "\n\"quoted fallback\"";
            money[row] = 1.2500m + (row % 17) / 10000m;
            text.Append(9007199254740993L + row).Append(',')
                .Append(money[row].ToString(CultureInfo.InvariantCulture)).Append(',');
            if (row == 1027) text.Append('"').Append(names[row].Replace("\"", "\"\"")).Append('"');
            else text.Append(names[row]);
            text.Append('\n');
        }
        ParallelRefillRow[] actual;
        using var input = new MemoryStream(Encoding.UTF8.GetBytes(text.ToString()));
        using (var reader = CsvDocument.OpenReader(input,
            options: new CsvLoadOptions { Culture = CultureInfo.InvariantCulture })) {
            Assert.True(reader.HasRows);
            actual = reader.RowsAsParallel<ParallelRefillRow>(new ParallelRowMappingOptions {
                BatchSize = 1024, MaxDegreeOfParallelism = 2,
            }).ToArray();
        }
        Assert.Equal(count, actual.Length);
        for (int row = 0; row < count; row++) {
            Assert.Equal(9007199254740993L + row, actual[row].Id);
            Assert.Equal(decimal.GetBits(money[row]), decimal.GetBits(actual[row].Money));
            Assert.Equal(names[row], actual[row].Name);
        }
    }

    public sealed class ParallelRefillRow {
        public long Id { get; set; }
        public decimal Money { get; set; }
        public string Name { get; set; } = string.Empty;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NonAsciiFieldsDecodeAsTheEncodingDoesAtEveryLength(bool quoted) {
        var fields = new List<byte[]>();
        foreach (int length in new[] { 1, 2, 7, 127, 128, 129, 254, 255, 256, 257, 600 }) {
            string filler = new('a', length);
            fields.Add(Encoding.UTF8.GetBytes(filler + "ż"));
            fields.Add(Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("漢😀", length))));
            // A character cut short, a stray continuation byte and an encoded surrogate are replaced.
            fields.Add(Encoding.ASCII.GetBytes(filler).Concat(new byte[] { 0xE6, 0xBC }).ToArray());
            fields.Add(new byte[] { 0x80 }.Concat(Encoding.UTF8.GetBytes(filler + "é")).ToArray());
            fields.Add(new byte[] { 0xED, 0xA0, 0x80 }.Concat(Encoding.ASCII.GetBytes(filler)).ToArray());
        }

        using var stream = new MemoryStream();
        stream.Write("Value,Next\n"u8);
        foreach (byte[] field in fields) {
            if (quoted) stream.WriteByte((byte)'"');
            stream.Write(field);
            stream.Write(quoted ? "\"\"\",end\n"u8 : ",end\n"u8);
        }

        stream.Position = 0;
        using CsvDataReader reader = CsvDocument.OpenReader(stream);
        foreach (byte[] field in fields) {
            Assert.True(reader.Read());
            Assert.Equal(Encoding.UTF8.GetString(field) + (quoted ? "\"" : ""), reader.GetString(0));
            Assert.Equal("end", reader.GetString(1));
        }

        Assert.False(reader.Read());
    }
}
#endif
