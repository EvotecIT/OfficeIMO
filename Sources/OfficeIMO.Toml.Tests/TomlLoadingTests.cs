using System.Text;
using Xunit;

namespace OfficeIMO.Toml.Tests;

// Loading contracts outside toml-test: limits, cancellation, encodings and the codes and positions of errors.
public class TomlLoadingTests {
    [Fact]
    public void MixedAssignmentsKeepDottedKeysAndValuePositionsAcrossLines() {
        const string input = "alpha_1-x\t. 'β' = { name = 'abc', flags = [true, false] }\n" +
            "   # note\r\nalpha_1-x . other = \"def\"\n";
        using var doc = TomlDocument.Load(Encoding.UTF8.GetBytes(input));
        var parent = doc.Root["alpha_1-x"].AsTable();
        Assert.Equal("abc", parent["β"].AsTable()["name"].AsString());
        var other = parent["other"];
        Assert.Equal("def", other.AsString());
        Assert.Equal((3, 21), (other.Start.Line, other.Start.Column));
        Assert.Equal(input, doc.ToString());
    }

    [Fact]
    public void WideTableKeepsDistinctKeysAndReportsQuotedDuplicatesAfterGrowth() {
        var input = new StringBuilder("[deps]\n");
        for (int i = 0; i < 128; i++) input.Append($"pkg{i} = 'value{i}'\n");
        input.Append("Pkg0 = 'other'\n");
        using var document = TomlDocument.Parse(input.ToString());
        var table = document.Root["deps"].AsTable();
        Assert.Equal("value0", table["pkg0"].AsString());
        Assert.Equal("other", table["Pkg0"].AsString());
        Assert.True(table.Remove("pkg0"));
        Assert.Equal("value127", table["pkg127"].AsString());
        table.Add("pkg0", "new");
        Assert.Equal("new", table["pkg0"].AsString());

        var duplicate = Assert.Throws<TomlException>(() => TomlDocument.Parse(input + "'pkg0' = 'again'\n"));
        Assert.Equal((TomlErrorCodes.DuplicateKey, 131, 1), (duplicate.Code, duplicate.Line, duplicate.Column));
    }

    [Theory]
    [InlineData("'", "")]
    [InlineData("\"", "content")]
    [InlineData("'", "Łódź")]
    public void Utf8StringQuotesCanFallOnEitherSideOfAChunkBoundary(string quote, string value) {
        const string key = "\nx = ";
        foreach (int quoteOffset in new[] { 32767, value.Length == 0 ? 32768 : 32768 - value.Length - 1 }) {
            string input = "#" + new string('a', quoteOffset - key.Length - 1) + key +
                quote + value + quote + "\n#" + new string('z', 16000);
            using var document = TomlDocument.Load(Encoding.UTF8.GetBytes(input));
            Assert.Equal(value, document.Root["x"].AsString());
            Assert.Equal(input, document.ToString());
        }
    }

    [Fact]
    public async Task LargeUtf8PreservesSplitSurrogatesLongValuesAndEditsAcrossLoads() {
        // Put a surrogate pair across a 32K boundary and the next scalar across several more.
        const string prefix = "title = '";
        string title = new string('x', 32767 - prefix.Length) + "\U0001F600!";
        string body = new string('Ł', 70000);
        string text = $"{prefix}{title}'\r\nbody = '{body}'\r\nid = 12 # keep\r\n";
        byte[] bytes = Encoding.UTF8.GetBytes("\uFEFF" + text);
        using var direct = TomlDocument.Load(bytes);
        using var stream = new MemoryStream(bytes);
        using var loaded = TomlDocument.Load(stream);
        stream.Position = 0;
        using var asyncLoaded = await TomlDocument.LoadAsync(stream);
        Array.Clear(bytes, 0, bytes.Length);
        using var other = TomlDocument.Load(Encoding.UTF8.GetBytes("#" + new string('z', body.Length * 2)));
        foreach (TomlDocument document in new[] { direct, loaded, asyncLoaded }) {
            using var saved = new MemoryStream();
            await document.SaveAsync(saved);
            Assert.Equal("\uFEFF" + text, Encoding.UTF8.GetString(saved.ToArray()));
            Assert.Equal("12", document.Select("id")!.AsString());
            Assert.Equal(12L, Assert.IsType<TomlValue>(document.Select("id")).Value);
            Assert.Equal(title, Assert.IsType<TomlValue>(document.Select("title")).Value);
            Assert.Equal(body, Assert.IsType<TomlValue>(document.Select("body")).Value);
            document.Root.Set("id", 24);
            Assert.Equal(text.Replace("id = 12", "id = 24"), document.ToString());
        }
    }

    // The second 32K block is all ASCII between two that are not, and a value crosses each block boundary.
    [Theory]
    [InlineData("é", "ż")]
    [InlineData("", "ż")]
    [InlineData("", "")]
    public void Utf8InputMixingAsciiAndOtherTextKeepsValuesPositionsAndBytes(string first, string last) {
        string Lines(char letter) => string.Concat(Enumerable.Range(0, 900).Select(i => $"{letter}{i} = \"value {i} of a line\" # note\r\n"));
        string text = $"# {first}\r\n{Lines('a')}hex = 0xFf\r\n{Lines('b')}{Lines('c')}date = 2026-01-02 03:04:05Z\r\nend = 'tail'\r\n# {last}\r\n";
        byte[] bytes = Encoding.UTF8.GetBytes(text);
        using var document = TomlDocument.Load(bytes);
        byte[] original = (byte[])bytes.Clone();
        Array.Clear(bytes, 0, bytes.Length);

        Assert.Equal(original, document.ToBytes());
        foreach (char letter in "abc") {
            for (int i = 0; i < 900; i++) Assert.Equal($"value {i} of a line", document.Root[letter.ToString() + i].AsString());
        }
        Assert.Equal(255L, document.Root["hex"].GetValue<long>());
        Assert.Equal(2704, document.Root["end"].Start.Line);
        Assert.Equal(text.IndexOf("'tail'", StringComparison.Ordinal), document.Root["end"].Start.Offset);

        document.Root.Set("end", "done");
        Assert.Equal(text.Replace("'tail'", "'done'"), Encoding.UTF8.GetString(document.ToBytes()));
        Assert.Equal("value 899 of a line", document.Root["c899"].AsString());
    }

    [Fact]
    public void LargeUtf8ReportsMalformedInputBeforeSyntaxAndKeepsDuplicateKeyPositions() {
        string prefix = "#" + new string('a', 50000) + "\r\n";
        byte[] bytes = Encoding.UTF8.GetBytes(prefix + "id = 1\nid = 2\n#?");
        var duplicate = Assert.Throws<TomlException>(() => TomlDocument.Load(bytes));
        Assert.Equal((TomlErrorCodes.DuplicateKey, 3, 1), (duplicate.Code, duplicate.Line, duplicate.Column));
        bytes[bytes.Length - 1] = 0xc3;
        var invalid = Assert.Throws<TomlException>(() => TomlDocument.Load(bytes));
        Assert.Equal((TomlErrorCodes.InvalidEncoding, 4, 2), (invalid.Code, invalid.Line, invalid.Column));
    }

    [Theory]
    [InlineData("a = [[[[1]]]]\n", nameof(TomlLoadOptions.MaxDepth))]
    [InlineData("a.b.c.d.e = 1\n", nameof(TomlLoadOptions.MaxDepth))]
    [InlineData("[a.b.c.d.e]\n", nameof(TomlLoadOptions.MaxDepth))]
    [InlineData("a = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]\n", nameof(TomlLoadOptions.MaxNodes))]
    [InlineData("a = \"0123456789\"\n", nameof(TomlLoadOptions.MaxScalarLength))]
    [InlineData("a = 1\nb = 2\nc = 3\n", nameof(TomlLoadOptions.MaxInputBytes))]
    public void LimitsStopLoadingWithTheirName(string toml, string limit) {
        var options = new TomlLoadOptions { MaxDepth = 4, MaxNodes = 8, MaxScalarLength = 8, MaxInputBytes = limit == nameof(TomlLoadOptions.MaxInputBytes) ? 16 : long.MaxValue };
        OfficeLimitExceededException ex = Assert.Throws<OfficeLimitExceededException>(() => TomlDocument.Load(new MemoryStream(Encoding.UTF8.GetBytes(toml)), options));
        Assert.Equal(limit, ex.LimitName);
        Assert.Equal(TomlErrorCodes.LimitExceeded, ex.Code);
    }

    [Fact]
    public void UntrustedDefaultsAreBoundedAndIndependent() {
        TomlLoadOptions options = TomlLoadOptions.UntrustedDefaults;
        Assert.Equal(16L * 1024 * 1024, options.MaxInputBytes);
        Assert.Equal(64, options.MaxDepth);
        options.MaxDepth = 2;
        Assert.Equal(64, TomlLoadOptions.UntrustedDefaults.MaxDepth);
    }

    [Fact]
    public async Task LoadingObservesCancellation() {
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => TomlDocument.LoadAsync(new MemoryStream(Encoding.UTF8.GetBytes("a = 1\n")), null, cancelled.Token));
        var reader = new TomlReader(string.Concat(Enumerable.Repeat("a = [1]\n", 3000)).Replace("a =", "k ="), null, cancelled.Token);
        Assert.Throws<OperationCanceledException>(() => { while (reader.Read()) { } });
    }

    [Fact]
    public void AByteOrderMarkIsKeptOnSave() {
        byte[] bytes = { 0xEF, 0xBB, 0xBF, (byte)'a', (byte)' ', (byte)'=', (byte)' ', (byte)'1', (byte)'\n' };
        using TomlDocument doc = TomlDocument.Load(new MemoryStream(bytes));
        doc.Root.Add("b", 2);
        var output = new MemoryStream();
        doc.Save(output);
        Assert.Equal(new byte[] { 0xEF, 0xBB, 0xBF }, output.ToArray().Take(3));
        Assert.Equal("a = 1\nb = 2\n", Encoding.UTF8.GetString(output.ToArray(), 3, (int)output.Length - 3));
    }

    [Fact]
    public void SavingToAPathMakesItTheFileLaterSavesWrite() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-toml-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "out.toml");
            using TomlDocument doc = TomlDocument.Parse("a = 1\n");
            doc.Save(path);
            Assert.Equal(path, doc.FilePath);
            doc.Root.Add("b", 2);
            doc.Save();
            Assert.Equal("a = 1\nb = 2\n", File.ReadAllText(path));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void InvalidUtf8ReportsTheLineOfTheBadByte() {
        byte[] bytes = Encoding.UTF8.GetBytes("a = 1\nb = \"x\"\n").Concat(new byte[] { (byte)'c', (byte)' ', (byte)'=', (byte)' ', (byte)'"', 0xC3, 0x28, (byte)'"', (byte)'\n' }).ToArray();
        TomlException ex = Assert.Throws<TomlException>(() => TomlDocument.Load(new MemoryStream(bytes)));
        Assert.Equal(TomlErrorCodes.InvalidEncoding, ex.Code);
        Assert.Equal(3, ex.Line);
    }

    [Theory]
    [InlineData("a = 1\na = 2\n", TomlErrorCodes.DuplicateKey, 2, 1)]
    [InlineData("[t]\nx = 1\n[t]\n", TomlErrorCodes.InvalidTable, 3, 2)]
    [InlineData("a = 1\n[[a]]\n", TomlErrorCodes.InvalidArrayOfTables, 2, 3)]
    [InlineData("a = { b = 1 }\na.c = 2\n", TomlErrorCodes.InvalidTable, 2, 1)]
    [InlineData("a = 01\n", TomlErrorCodes.InvalidInteger, 1, 5)]
    [InlineData("a = 9223372036854775808\n", TomlErrorCodes.InvalidInteger, 1, 23)]
    [InlineData("a = 12345678901234567_\n", TomlErrorCodes.InvalidInteger, 1, 22)]
    [InlineData("s = \"\\q\"\n", TomlErrorCodes.InvalidEscape, 1, 6)]
    [InlineData("d = 2021-02-30\n", TomlErrorCodes.InvalidDateTime, 1, 10)]
    [InlineData("a = 1 b = 2\n", TomlErrorCodes.UnexpectedToken, 1, 7)]
    [InlineData("a = [\n  1,\n  2\n", TomlErrorCodes.UnexpectedToken, 4, 1)]
    public void ErrorsCarryAStableCodeAndThePosition(string toml, string code, int line, int column) {
        TomlException ex = Assert.Throws<TomlException>(() => TomlDocument.Parse(toml));
        Assert.Equal(code, ex.Code);
        Assert.Equal((line, column), (ex.Line, ex.Column));
    }

    [Fact]
    public void ErrorsConvertToDiagnosticsWithTheCatalogCodeAndASeparateLocation() {
        TomlException ex = Assert.Throws<TomlException>(() => TomlDocument.Parse("a = 1\na = 2\n"));

        OfficeDiagnostic diagnostic = ex.ToDiagnostic();

        Assert.Equal("toml-load-duplicate-key", diagnostic.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
        Assert.Equal("2:1", diagnostic.Location);
        Assert.Equal("TOML", diagnostic.Format);
        Assert.Equal("The key 'a' is already defined.", diagnostic.Message);
    }

    [Fact]
    public void KeysReportTheSourceTextOfTheSegmentThatNamesThem() {
        const string toml = "title = 1\nsite . \"base.url\" = 2\n[a.b]\nx = 3\n[[c]]\n[[c]]\n";
        using TomlDocument doc = TomlDocument.Parse(toml);
        string KeyText(TomlNode node) => toml.Substring((int)node.KeyStart.Offset, (int)(node.KeyEnd.Offset - node.KeyStart.Offset));

        Assert.Equal("title", KeyText(doc.Root["title"]));
        Assert.Equal((1, 1), (doc.Root["title"].KeyStart.Line, doc.Root["title"].KeyStart.Column));
        // A table made by a dotted key is named by its segment of that key; a quoted segment keeps its quotes.
        Assert.Equal("site", KeyText(doc.Root["site"]));
        Assert.Equal("\"base.url\"", KeyText(doc.Select("site[\"base.url\"]")!));
        // An implicit table is named by its segment of the first header that goes through it.
        Assert.Equal((3, 2), (doc.Root["a"].KeyStart.Line, doc.Root["a"].KeyStart.Column));
        Assert.Equal("b", KeyText(doc.Select("a.b")!));
        Assert.Equal("c", KeyText(doc.Root["c"]));
        Assert.Equal((5, 3), (doc.Root["c"].KeyStart.Line, doc.Root["c"].KeyStart.Column));
        Assert.Equal(default, doc.Select("c[1]")!.KeyStart);
        Assert.Equal(default, doc.Root.Add("added", 1).KeyStart);
    }

    [Fact]
    public void TypedReadsConvertAcrossNumericAndDateTypes() {
        using TomlDocument doc = TomlDocument.Parse("i = 42\nf = 2.0\nh = 2.5\nd = 1979-05-27\nt = 07:32:00.5\no = 1979-05-27T07:32:00-07:00\n");
        Assert.Equal(42.0, doc.Root["i"].GetValue<double>());
        Assert.Equal(2, doc.Root["f"].GetValue<int>());
        Assert.False(doc.Root["h"].TryGetValue(out int _));
        Assert.Equal(new DateTime(1979, 5, 27), doc.Root["d"].GetValue<DateTime>());
        Assert.Equal(new TimeSpan(0, 7, 32, 0, 500), doc.Root["t"].GetValue<TimeSpan>());
        Assert.Equal(new DateTimeOffset(1979, 5, 27, 14, 32, 0, TimeSpan.Zero), doc.Root["o"].GetValue<DateTimeOffset>());
        Assert.Equal("1979-05-27", doc.Root["d"].AsString());
        Assert.Throws<FormatException>(() => doc.Root["d"].GetValue<DateTimeOffset>());
        Assert.Throws<NotSupportedException>(() => doc.Root["i"].GetValue<Guid>());
    }
}
