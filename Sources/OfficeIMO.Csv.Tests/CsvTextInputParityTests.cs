using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Csv;
using Xunit;

namespace OfficeIMO.Csv.Tests;

/// <summary>The same content reads the same from bytes, from text and through the general text parser.</summary>
public class CsvTextInputParityTests {
    private const string LoneSurrogate = "\uD800";

    public static TheoryData<string, string> Documents() => new() {
        { "plain", "Id,Name\n1,Ada\n2,\"O\"\"Neil, B\"\n3,\n" },
        { "uneven", "Id,Name,City\n1,Ada\n2,Bob,Oslo,extra\n\n3,Żółć,\"two\r\nlines\"\n" },
        { "comments", "# note\nId,Name\n# \"quoted\n1,Ada\n#2,Bob\n" },
        { "w3c", "#Version: 1.0\n#Fields: date time\n2026-01-01 10:00\n" },
        { "broken", "Id,Name\n1,\"a\"b\n2,Bob\n3,\"open\n" },
        { "empty", "" },
        { "header", "Id,Id,\n" },
        { "bom", "\uFEFFId,Name\n1,NA\n" }
    };

    [Theory]
    [MemberData(nameof(Documents))]
    public async Task DocumentsLoadTheSameFromBytesTextAndOtherEncodings(string name, string text) {
        _ = name;
        foreach (Action<CsvLoadOptions> configure in new Action<CsvLoadOptions>[] {
            _ => { },
            o => { o.NullValue = "NA"; o.InternStrings = true; o.TrimWhitespace = true; },
            o => { o.HasHeaderRow = false; o.SkipInitialRecords = 1; },
            o => o.Headers = new[] { "A", "B" },
            o => { o.SkipCommentRows = true; o.AllowEmptyLines = true; o.StaticColumns = new Dictionary<string, object?> { ["Source"] = 7 }; },
            o => { o.QuoteParsingMode = CsvQuoteParsingMode.Strict; o.ParseErrorAction = CsvParseErrorAction.SkipRow; },
            o => o.ColumnCountMismatchPolicy = CsvColumnCountMismatchPolicy.Strict,
            o => o.DetectDelimiter = true
        }) {
            CsvLoadOptions Options(Encoding? encoding = null) {
                var options = new CsvLoadOptions { Encoding = encoding };
                configure(options);
                return options;
            }

            // UTF-16 input always uses the general text parser.
            string expected = Describe(() => CsvDocument.Load(new MemoryStream(Encoding.Unicode.GetBytes(text)), Options(Encoding.Unicode)));
            byte[] utf8 = Encoding.UTF8.GetBytes(text);
            Assert.Equal(expected, Describe(() => CsvDocument.Load(new MemoryStream(utf8), Options())));
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".csv");
            try {
                File.WriteAllBytes(path, utf8);
                Assert.Equal(expected, Describe(() => CsvDocument.Load(path, Options())));
                CsvDocument? loaded = null;
                Exception? failure = await Record.ExceptionAsync(async () => loaded = await CsvDocument.LoadAsync(path, Options()));
                Assert.Equal(expected, Describe(() => failure is null ? loaded! : throw failure));
            } finally { File.Delete(path); }

            // A byte order mark is part of decoded text.
            if (text.StartsWith("\uFEFF", StringComparison.Ordinal)) continue;
            Assert.Equal(expected, Describe(() => CsvDocument.Parse(text, Options())));
        }
    }

    [Fact]
    public void TextKeepsUnpairedSurrogatesAndCharactersAcrossTheReadBuffer() {
        var text = new StringBuilder("Id,Value\n");
        for (int i = 0; i < 60000; i++) text.Append(i).Append(",a😀ż").Append(i % 7).Append('\n');
        foreach (string tail in new[] { "last,end\n", "last," + LoneSurrogate + "\n" }) {
            foreach (TextReader source in new TextReader[] { new StringReader(text + tail), new OddReader(text + tail) }) {
                using CsvDataReader reader = CsvDocument.OpenReader(source);
                for (int i = 0; i < 60000; i++) {
                    Assert.True(reader.Read());
                    Assert.Equal(i, reader.GetInt32(0));
                    Assert.Equal("a😀ż" + i % 7, reader.GetString(1));
                }

                Assert.True(reader.Read());
                Assert.Equal(tail.Substring(5).TrimEnd('\n'), reader.GetString(1));
                Assert.False(reader.Read());
            }
        }
    }

    public enum NullRoute { ReaderText, ReaderGeneralText, ReaderStream, ReaderAsync, Parse, LoadStream, LoadGeneral, DocumentReader, DataTable, ParallelRecords }

    [Theory]
    [CombinatorialNullRoutes]
    public async Task BackslashDialectTellsTheNullMarkerFromItsEscapedText(NullRoute route, bool intern) {
        const string text = "Id\tValue\n1\t\\N\n2\t\\\\N\n3\ta\\tb\n4\t\\\\N\n5\t\\N\n6\t\n7\tx\\y\\\n";
        CsvLoadOptions options = CsvProfiles.CreateLoadOptions(CsvProfile.Tsv);
        options.EscapeMode = CsvEscapeMode.Backslash;
        options.NullValue = "\\N";
        options.InternStrings = intern;
        byte[] bytes = Encoding.UTF8.GetBytes(text);
        string?[] values;
        switch (route) {
            case NullRoute.ReaderText: values = Read(CsvDocument.OpenReader(new StringReader(text), options)); break;
            case NullRoute.ReaderGeneralText:
                values = Read(CsvDocument.OpenReader(new StringReader(text + "8\t" + LoneSurrogate + "\n"), options)).Take(7).ToArray();
                break;
            case NullRoute.ReaderStream: values = Read(CsvDocument.OpenReader(new MemoryStream(bytes), options: options)); break;
            case NullRoute.Parse: values = Rows(CsvDocument.Parse(text, options)); break;
            case NullRoute.LoadStream: values = Rows(CsvDocument.Load(new MemoryStream(bytes), options)); break;
            case NullRoute.LoadGeneral:
                options.Encoding = Encoding.Unicode;
                values = Rows(CsvDocument.Load(new MemoryStream(Encoding.Unicode.GetBytes(text)), options));
                break;
            case NullRoute.DocumentReader: values = Read(CsvDocument.Parse(text, options).CreateDataReader()); break;
            case NullRoute.DataTable:
                values = CsvDocument.Parse(text, options).ToDataTable().Rows.Cast<DataRow>().Select(row => row[1] as string).ToArray();
                break;
#if NET8_0_OR_GREATER
            case NullRoute.ReaderAsync: values = Read(await CsvDocument.OpenReaderAsync(new MemoryStream(bytes), options: options)); break;
            case NullRoute.ParallelRecords:
                values = CsvDocument.ReadTextRowsAsParallel<string?>(text, _ => row => row.IsNull(1) ? null : row.GetString(1), options,
                    new ParallelRowMappingOptions { MaxDegreeOfParallelism = 2, BatchSize = 2 }).ToArray();
                break;
#endif
            default: return;
        }

        await Task.CompletedTask;
        Assert.Equal(new[] { null, "\\N", "a\tb", "\\N", null, "", "x\\y\\" }, values);
    }

    [Fact]
    public void BackslashDialectWritesTheNullMarkerWithoutEscapes() {
        const string expected = "Id\tValue\n1\t\\N\n2\t\\\\N\n3\ta\\tb\n";
        string[] columns = { "Id", "Value" };
        object?[][] rows = { new object?[] { 1, null }, new object?[] { 2, "\\N" }, new object?[] { 3, "a\tb" } };
        string?[][] text = rows.Select(row => new[] { row[0]!.ToString(), (string?)row[1] }).ToArray();
        var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Value", typeof(string));
        foreach (object?[] row in rows) table.Rows.Add(row);
        foreach (Action<CsvRowWriter> write in new Action<CsvRowWriter>[] {
            writer => writer.WriteRows(columns, rows),
            writer => writer.WriteTextRows(columns, text),
            writer => { foreach (object?[] row in rows) writer.WriteRow(columns, row); },
            writer => { foreach (string?[] row in text) writer.WriteTextRow(columns, row); },
            writer => { foreach (object?[] row in rows) writer.WriteObject(new { Id = (int)row[0]!, Value = (string?)row[1] }); },
            writer => { using IDataReader reader = table.CreateDataReader(); writer.WriteDataReader(reader); },
#if NET8_0_OR_GREATER
            writer => {
                foreach (string?[] row in text)
                    writer.WriteUtf8Row(columns, row.Select(value => value is null ? (ReadOnlyMemory<byte>?)null : Encoding.UTF8.GetBytes(value)).ToArray());
            }
#endif
        }) {
            using var output = new MemoryStream();
            var options = new CsvWriterOptions {
                Delimiter = '\t', QuoteMode = CsvQuoteMode.Never, EscapeMode = CsvEscapeMode.Backslash, NullValue = "\\N", NewLine = "\n", LeaveOpen = true
            };
            using (CsvRowWriter writer = CsvDocument.CreateWriter(output, options)) write(writer);
            Assert.Equal(expected, Encoding.UTF8.GetString(output.ToArray()));
        }

        CsvDocument document = CsvDocument.Create().Headers(columns);
        foreach (object?[] row in rows) document.AddRow(row);
        CsvSaveOptions save = CsvProfiles.CreateSaveOptions(CsvProfile.Tsv);
        save.EscapeMode = CsvEscapeMode.Backslash;
        save.NullValue = "\\N";
        Assert.Equal(expected, document.ToCsv(save));
    }

#if NET8_0_OR_GREATER
    [Theory]
    [InlineData("0"), InlineData("-0"), InlineData("+7"), InlineData("007"), InlineData("1."), InlineData(".5"), InlineData("-.5"), InlineData(".")]
    [InlineData("-"), InlineData(""), InlineData(" 1"), InlineData("1 "), InlineData("1,5"), InlineData("1e5"), InlineData("0x1"), InlineData("NaN")]
    [InlineData("2147483647"), InlineData("2147483648"), InlineData("-2147483648"), InlineData("9223372036854775807"), InlineData("9223372036854775808")]
    [InlineData("-9223372036854775808"), InlineData("18446744073709551616"), InlineData("0.1"), InlineData("0.30000000000000004"), InlineData("9007199254740993")]
    [InlineData("9007199254740991.5"), InlineData("0.0000000000000000001"), InlineData("123456789.123456789"), InlineData("1.10"), InlineData("-0.00")]
    [InlineData("79228162514264337593543950335"), InlineData("1.2.3"), InlineData("--1"), InlineData("١")]
    public void NumbersReadAsTheFrameworkParsesThem(string value) {
        CultureInfo invariant = CultureInfo.InvariantCulture;
        string csv = "A,B\n" + (value.Contains(',') ? "\"" + value + "\"" : value) + ",x\n";
        foreach (Func<CsvDataReader> open in new Func<CsvDataReader>[] {
            () => CsvDocument.OpenReader(new StringReader(csv)),
            () => CsvDocument.OpenReader(new StringReader(csv.Replace("x", LoneSurrogate))),
            () => CsvDocument.OpenReader(new MemoryStream(Encoding.UTF8.GetBytes(csv)))
        }) {
            using CsvDataReader reader = open();
            Assert.True(reader.Read());
            Same(double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, invariant, out double real), real, () => reader.GetDouble(0));
            Same(decimal.TryParse(value, NumberStyles.Number | NumberStyles.AllowExponent, invariant, out decimal exact), exact, () => reader.GetDecimal(0));
            Same(int.TryParse(value, NumberStyles.Any, invariant, out int small), small, () => reader.GetInt32(0));
            Same(long.TryParse(value, NumberStyles.Any, invariant, out long large), large, () => reader.GetInt64(0));
        }

        static void Same<T>(bool parsed, T expected, Func<T> read) where T : struct, IFormattable {
            if (parsed) {
                T actual = read();
                Assert.Equal(expected, actual);
                Assert.Equal(expected.ToString(null, CultureInfo.InvariantCulture), actual.ToString(null, CultureInfo.InvariantCulture));
            } else Assert.ThrowsAny<Exception>(() => read());
        }
    }
#endif

    [Theory]
    [InlineData("\u00A0a\\tb\u2003 ", "a\tb")]
    [InlineData("\u00A0\\N\u00A0", null)]
    [InlineData("\u00A0\\\\N\u00A0", "\\N")]
    public void EscapesAndNullMarkersSurviveUnicodeTrimming(string field, string? expected) {
        CsvLoadOptions options = CsvProfiles.CreateLoadOptions(CsvProfile.Tsv);
        options.EscapeMode = CsvEscapeMode.Backslash;
        options.TrimWhitespace = true;
        options.NullValue = "\\N";
        string text = "A\tB\n" + field + "\tx\n";
        Assert.Equal(expected, CsvDocument.Parse(text, options).AsEnumerable().Single()[0]);
        using CsvDataReader reader = CsvDocument.OpenReader(new MemoryStream(Encoding.UTF8.GetBytes(text)), options);
        Assert.True(reader.Read());
        Assert.Equal(expected, reader.IsDBNull(0) ? null : reader.GetString(0));
    }

    [Fact]
    public void FilesFromEarlierVersionsReadWithTheEscapedMarker() {
        CsvLoadOptions options = CsvProfiles.CreateLoadOptions(CsvProfile.Tsv);
        options.EscapeMode = CsvEscapeMode.Backslash;
        options.NullValue = "\\\\N";
        CsvDocument document = CsvDocument.Parse("A\tB\n\\\\N\tx\n", options);
        Assert.Null(document.AsEnumerable().Single()[0]);
    }

    [Fact]
    public void AHeaderForTheGeneralParserReportsErrorsAndProgressOnce() {
        const string text = "xxxxxxxxxxxxx\n#Fields:A\n1\n";
        foreach (bool load in new[] { true, false }) {
            var progress = new List<long>();
            var options = new CsvLoadOptions {
                MaxFieldLength = 12, ParseErrorAction = CsvParseErrorAction.SkipRow, MaxParseErrors = 1,
                ProgressReportInterval = 1, ProgressCallback = report => progress.Add(report.RecordsRead)
            };
            if (load) {
                CsvDocument document = CsvDocument.Parse(text, options);
                Assert.Equal("1", document.AsEnumerable().Single().AsString("A"));
                Assert.Single(document.ParseErrors);
                Assert.Equal(progress.Distinct(), progress);
            } else {
                using CsvDataReader reader = CsvDocument.OpenReader(new StringReader(text), options);
                Assert.True(reader.Read());
                Assert.Equal("1", reader.GetString(reader.GetOrdinal("A")));
                Assert.False(reader.Read());
                Assert.Single(reader.ParseErrors);
            }
        }
    }

    [Fact]
    public void BooleansWithSurroundingSpacesInferAsBoolean() {
        var options = new CsvLoadOptions { InferSchema = true };
        using CsvDataReader reader = CsvDocument.OpenReader(new StringReader("Flag,B\n true ,x\nFALSE,y\n"), options);
        Assert.Equal(typeof(bool), reader.GetFieldType(0));
        Assert.True(reader.Read());
        Assert.True(reader.GetBoolean(0));
    }

    [Fact]
    public void ANullMarkerThatNoFieldCanHoldIsRefusedBeforeWriting() {
        var options = new CsvWriterOptions {
            Delimiter = '\t', QuoteMode = CsvQuoteMode.Never, EscapeMode = CsvEscapeMode.Backslash, NullValue = "a\tb"
        };
        using var output = new StringWriter();
        Assert.Throws<ArgumentException>(() => CsvDocument.CreateWriter(output, options));
        options.NullValue = "\\t"; // also the escaped form of a tab
        Assert.Throws<ArgumentException>(() => CsvDocument.CreateWriter(output, options));

        options.DelimiterText = "a\\a";
        options.NullValue = "a\\"; // the delimiter after it would be found one character early
        Assert.Throws<ArgumentException>(() => CsvDocument.CreateWriter(output, options));

        CsvLoadOptions tabs = CsvProfiles.CreateLoadOptions(CsvProfile.Tsv);
        var save = new CsvSaveOptions { QuoteMode = CsvQuoteMode.Never, EscapeMode = CsvEscapeMode.Backslash, NullValue = "a,b", NewLine = "\n" };
        Assert.Equal("A\nx\n", CsvDocument.Parse("A\nx\n", tabs).ToCsv(save));
    }

    [Fact]
    public void AStrictDecoderAlsoChecksSkippedComments() {
        byte[] content = { (byte)'#', 0xFF, (byte)'\n', (byte)'A', (byte)'\n', (byte)'1', (byte)'\n' };
        var options = new CsvLoadOptions { Encoding = new UTF8Encoding(false, throwOnInvalidBytes: true) };
        Assert.Throws<DecoderFallbackException>(() => CsvDocument.Load(new MemoryStream(content), options));

        options = CsvProfiles.CreateLoadOptions(CsvProfile.Tsv);
        options.EscapeMode = CsvEscapeMode.Backslash;
        options.Encoding = new UTF8Encoding(false, throwOnInvalidBytes: true);
        Assert.Throws<DecoderFallbackException>(() => {
            using CsvDataReader reader = CsvDocument.OpenReader(new MemoryStream(content), options);
            while (reader.Read()) { }
        });

        // A marker that UTF-8 cannot hold matches nothing and does not stop the read.
        options.NullValue = LoneSurrogate;
        using (CsvDataReader reader = CsvDocument.OpenReader(new MemoryStream(Encoding.UTF8.GetBytes("A\n1\n")), options)) {
            Assert.True(reader.Read());
            Assert.Equal("1", reader.GetString(0));
        }

        // A quote in a comment takes another path.
        content = new byte[] { (byte)'#', (byte)'"', 0xFF, (byte)'"', (byte)'\n', (byte)'A', (byte)'\n', (byte)'1', (byte)'\n' };
        options = new CsvLoadOptions { Encoding = new UTF8Encoding(false, throwOnInvalidBytes: true) };
        Assert.Throws<DecoderFallbackException>(() => {
            using CsvDataReader reader = CsvDocument.OpenReader(new MemoryStream(content), options);
            while (reader.Read()) { }
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DecodedTextKeepsALeadingByteOrderMarkCharacter(bool encodingWithPreamble) {
        var options = new CsvLoadOptions { Encoding = encodingWithPreamble ? Encoding.UTF8 : null };
        const string text = "\uFEFFId\n1\n";
        Assert.Equal("\uFEFFId", CsvDocument.Parse(text, options).Headers.Single());
        using (CsvDataReader reader = CsvDocument.OpenReader(new StringReader(text), options)) Assert.Equal("\uFEFFId", reader.GetName(0));

        CsvDocument bytes = CsvDocument.Load(new MemoryStream(new UTF8Encoding(false).GetBytes(text)), options);
        Assert.Equal("Id", bytes.Headers.Single());
    }

    /// <summary>Returns uneven parts of the text, so parts end inside surrogate pairs.</summary>
    private sealed class OddReader(string text) : TextReader {
        private int _position;

        public override int Read(char[] buffer, int index, int count) {
            int length = Math.Min(Math.Min(count, 777), text.Length - _position);
            text.CopyTo(_position, buffer, index, length);
            _position += length;
            return length;
        }
    }

    private static string?[] Read(CsvDataReader reader) {
        using (reader) {
            var values = new List<string?>();
            while (reader.Read()) values.Add(reader.IsDBNull(1) ? null : reader.GetString(1));
            return values.ToArray();
        }
    }

    private static string?[] Rows(CsvDocument document) => document.AsEnumerable().Select(row => (string?)row[1]).ToArray();

    private static string Describe(Func<CsvDocument> load) {
        CsvDocument document;
        try { document = load(); } catch (Exception exception) { return exception.GetType().Name + ": " + exception.Message; }
        var text = new StringBuilder(string.Join("|", document.Headers));
        foreach (CsvRow row in document.AsEnumerable()) {
            text.Append('\n');
            for (int i = 0; i < row.FieldCount; i++) text.Append(row[i] is null ? "<null>" : row[i]!.GetType().Name + ":" + row[i]).Append('|');
        }

        foreach (CsvParseError error in document.ParseErrors) text.Append("\nerror ").Append(error.LineNumber).Append(' ').Append(error.Message);
        return text.ToString();
    }

    private sealed class CombinatorialNullRoutesAttribute : Xunit.Sdk.DataAttribute {
        public override IEnumerable<object[]> GetData(System.Reflection.MethodInfo testMethod) =>
            from NullRoute route in Enum.GetValues(typeof(NullRoute))
            from bool intern in new[] { false, true }
            select new object[] { route, intern };
    }
}
