using OfficeIMO.Reader;
using OfficeIMO.Reader.Json;
using OfficeIMO.Reader.Markdown;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderJsonModularTests {
    [Fact]
    public void DocumentReaderJson_ReadJsonStream_ParsesJsonIntoStructuredChunks() {
        var json =
            "{\n" +
            "  \"agent\": {\n" +
            "    \"name\": \"OfficeIMO\",\n" +
            "    \"version\": 1\n" +
            "  }\n" +
            "}";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(json), writable: false);

        var chunks = JsonReaderAdapter.Read(
            stream,
            sourceName: "agent.json",
            jsonOptions: new ReaderJsonOptions {
                ChunkRows = 2,
                IncludeMarkdown = true
            }).ToList();

        Assert.NotEmpty(chunks);
        Assert.All(chunks, c => Assert.Equal(ReaderInputKind.Json, c.Kind));
        Assert.Contains(chunks, c => (c.Text ?? string.Empty).Contains("$.agent.name", StringComparison.Ordinal));
        Assert.Contains(chunks, c => c.Tables != null && c.Tables.Count > 0 && c.Tables[0].Columns.Contains("Path", StringComparer.Ordinal));
        var table = Assert.Single(chunks.SelectMany(c => c.Tables ?? Array.Empty<ReaderTable>()));
        Assert.Equal(3, table.ColumnProfiles.Count);
        Assert.Equal(ReaderTableColumnKind.Text, table.ColumnProfiles[0].Kind);
        Assert.Equal(ReaderTableColumnKind.Text, table.ColumnProfiles[1].Kind);
        Assert.Equal(ReaderTableColumnKind.Mixed, table.ColumnProfiles[2].Kind);
        Assert.Equal(2, table.ColumnProfiles[2].NonEmptyCellCount);
        Assert.Equal(1, table.ColumnProfiles[2].NumericCellCount);
        Assert.All(chunks, c => {
            Assert.False(string.IsNullOrWhiteSpace(c.SourceId));
            Assert.False(string.IsNullOrWhiteSpace(c.SourceHash));
            Assert.False(string.IsNullOrWhiteSpace(c.ChunkHash));
            Assert.True(c.TokenEstimate.HasValue && c.TokenEstimate.Value >= 1);
            Assert.Equal(stream.Length, c.SourceLength);
            Assert.Null(c.SourceLastWriteUtc);
        });
    }

    [Fact]
    public void DocumentReaderJson_ReadJsonStream_NonSeekable_EnforcesMaxInputBytes() {
        var json =
            "{\n" +
            "  \"agent\": {\n" +
            "    \"name\": \"OfficeIMO\"\n" +
            "  }\n" +
            "}";
        using var stream = new NonSeekableReadStream(Encoding.UTF8.GetBytes(json));

        var ex = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => JsonReaderAdapter.Read(
            stream,
            sourceName: "agent.json",
            readerOptions: new ReaderOptions { MaxInputBytes = 16 },
            jsonOptions: new ReaderJsonOptions {
                ChunkRows = 2,
                IncludeMarkdown = true
            }).ToList());

        Assert.Contains("Input exceeds MaxInputBytes", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderJson_ReadJson_EmitsWarningForMalformedJson() {
        var path = Path.Combine(Path.GetTempPath(), "officeimo-bad-json-" + Guid.NewGuid().ToString("N") + ".json");
        try {
            File.WriteAllText(path, "{ bad json ");

            var warningChunk = Assert.Single(
                JsonReaderAdapter.Read(path, new ReaderOptions { ComputeHashes = true }),
                c => c.Kind == ReaderInputKind.Json &&
                     (c.Warnings?.Any(w => w.Contains("JSON parse error", StringComparison.OrdinalIgnoreCase)) ?? false));

            Assert.False(string.IsNullOrWhiteSpace(warningChunk.SourceId));
            Assert.False(string.IsNullOrWhiteSpace(warningChunk.SourceHash));
            Assert.False(string.IsNullOrWhiteSpace(warningChunk.ChunkHash));
            Assert.True(warningChunk.TokenEstimate.HasValue && warningChunk.TokenEstimate.Value >= 1);
            Assert.True(warningChunk.SourceLength.HasValue && warningChunk.SourceLength.Value > 0);
            Assert.True(warningChunk.SourceLastWriteUtc.HasValue);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void DocumentReaderJson_ReadJsonStream_EscapesComplexPropertyNamesInPaths() {
        const string json = "{\"service.name\":{\"port[0]\":443}}";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(json), writable: false);

        var chunks = JsonReaderAdapter.Read(
            stream,
            sourceName: "agent.json",
            jsonOptions: new ReaderJsonOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }).ToList();

        Assert.NotEmpty(chunks);
        Assert.Contains(chunks, c => (c.Text ?? string.Empty).Contains("$[\"service.name\"][\"port[0]\"]", StringComparison.Ordinal));
        Assert.Contains(chunks, c => (c.Markdown ?? string.Empty).Contains("$[\"service.name\"][\"port[0]\"]", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("MaxDepth", 2, "{\"a\":{\"b\":1}}", false)]
    [InlineData("MaxDepth", 2, "{\"a\":{\"b\":{}}}", true)]
    [InlineData("MaxDepth", 2, "[[[[[[[[[[1]]]]]]]]]]", true)]
    [InlineData("MaxNodes", 4, "[1,true,null]", false)]
    [InlineData("MaxNodes", 4, "[1,true,null,\"x\"]", true)]
    [InlineData("MaxScalarLength", 2, "{\"k\":\"\\u0041\\u0042\"}", false)]
    [InlineData("MaxScalarLength", 2, "{\"k\":\"abc\"}", true)]
    [InlineData("MaxScalarLength", 2, "{\"abc\":1}", true)]
    [InlineData("MaxScalarLength", 2, "[123]", true)]
    public void JsonBeyondALimitKeepsItsTextAndNamesTheLimit(string limit, int value, string json, bool exceeds) {
        var options = new ReaderJsonOptions {
            MaxDepth = limit == "MaxDepth" ? value : 32,
            MaxNodes = limit == "MaxNodes" ? value : 200_000,
            MaxScalarLength = limit == "MaxScalarLength" ? value : 1_048_576
        };
        var reader = new OfficeDocumentReaderBuilder().AddJsonHandler(options).Build();
        Func<OfficeDocumentReadResult> read = () => reader.ReadDocument(Encoding.UTF8.GetBytes(json), "bounded.json", new ReaderOptions { ComputeHashes = false });

        if (!exceeds) {
            OfficeDocumentReadResult result = read();
            Assert.Empty(result.Diagnostics);
            Assert.NotEmpty(result.Tables);
            return;
        }

        OfficeDocumentReadResult limited = read();
        Assert.Empty(limited.Tables);
        Assert.Contains(json, limited.Chunks.Select(chunk => chunk.Text));
        Assert.Contains(limited.Diagnostics, diagnostic => diagnostic.Message.Contains($"({value:N0}", StringComparison.Ordinal)
            && diagnostic.Message.Contains("Raise " + limit, StringComparison.Ordinal));
    }

    [Fact]
    public void JsonDefaultsReadLargeDeepExports() {
        var json = new StringBuilder();
        for (int level = 0; level < 39; level++) json.Append("{\"n\":");
        json.Append('[');
        for (int item = 0; item < 300_000; item++) json.Append(item == 0 ? "0" : ",0");
        json.Append(']').Append('}', 39);

        var reader = new OfficeDocumentReaderBuilder().AddJsonHandler().Build();
        OfficeDocumentReadResult result = reader.ReadDocument(Encoding.UTF8.GetBytes(json.ToString()), "export.json", new ReaderOptions { ComputeHashes = false });

        Assert.Empty(result.Diagnostics);
        Assert.NotEmpty(result.Tables);
    }

    [Theory]
    [InlineData("settings.jsonc", "// comment\n{\"agent\": {\"port\": 8080,}}")]
    [InlineData("settings.json5", "// comment\n{agent: {port: 0x1F90}}")]
    public void JsonWithCommentsAndJson5AreReadByExtension(string name, string text) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddJsonHandler().Build();
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(text));

        ReaderChunk chunk = Assert.Single(reader.Enumerate(stream, name));

        Assert.Equal(ReaderInputKind.Json, chunk.Kind);
        Assert.Contains("$.agent.port", chunk.Text, StringComparison.Ordinal);
        Assert.Contains("8080", chunk.Text, StringComparison.Ordinal);
        Assert.Null(chunk.Warnings);
    }

    [Fact]
    public void Json5ShowsNumbersAndRepeatedNamesLikeJson() {
        static string Read(string name, string text) {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(text));
            return Assert.Single(JsonReaderAdapter.Read(stream, name)).Text;
        }

        string json = Read("a.json", "{\"rate\": 1.50, \"rate\": 3.0, \"max\": 1E5}");
        Assert.Contains("$.rate | number | 1.50", json, StringComparison.Ordinal);
        Assert.Equal(json, Read("a.json5", "{rate: 1.50, rate: 3.0, max: 1E5}"));
    }

    // What follows the limit is not JSON, so reading it at all would give another warning than the limit.
    [Theory]
    [InlineData("MaxDepth", 1, "[[], NaN]")]
    [InlineData("MaxNodes", 3, "[1, 2, 3, NaN]")]
    [InlineData("MaxScalarLength", 4, "['abcde', NaN]")]
    [InlineData("MaxScalarLength", 4, "{abcde: NaN}")]
    [InlineData("MaxScalarLength", 4, "[1.250, NaN]")]
    public void Json5StopsAtTheLimitLikeJson(string limit, int value, string json5) {
        var options = new ReaderJsonOptions();
        typeof(ReaderJsonOptions).GetProperty(limit)!.SetValue(options, value);
        foreach ((string name, string text) in new[] {
            ("a.json5", json5), ("a.json", json5.Replace("'", "\"").Replace("{abcde", "{\"abcde\""))
        }) {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(text));
            string warning = Assert.Single(JsonReaderAdapter.Read(stream, name, jsonOptions: options).SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>()));
            Assert.Contains("Raise " + limit, warning);
        }
    }

    [Fact]
    public void Json5NumbersCountAsWritten() {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("0xFFFFFFFFFF"));
        ReaderChunk chunk = Assert.Single(JsonReaderAdapter.Read(stream, "a.json5", jsonOptions: new ReaderJsonOptions { MaxScalarLength = 12 }));
        Assert.Contains("1099511627775", chunk.Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("settings.json5", "{\n/*\n# Settings\n*/\nport: 8080\n}", ReaderInputKind.Json)]
    [InlineData("settings.jsonc", "{\n/*\n# Settings\n*/\n\"port\": 8080,\n}", ReaderInputKind.Json)]
    [InlineData("notes.json5", "# Notes\n\nport: 8080\n", ReaderInputKind.Markdown)]
    public void PreferContentKeepsJsonWhoseCommentsLookLikeMarkdown(string name, string text, ReaderInputKind expected) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddJsonHandler().AddMarkdownHandler().Build();
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(text));

        List<ReaderChunk> chunks = reader.Enumerate(stream, name, new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent }).ToList();
        Assert.NotEmpty(chunks);
        Assert.All(chunks, chunk => Assert.Equal(expected, chunk.Kind));
    }

    [Fact]
    public void Json5WarnsAboutMistakes() {
        using var invalid = new MemoryStream(Encoding.UTF8.GetBytes("{a: NaN}"));
        Assert.Contains(JsonReaderAdapter.Read(invalid, "invalid.json5"), chunk => chunk.Warnings is { Count: > 0 });
    }

    [Fact]
    public void JsonReadStopsWhenCancelled() {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("{\"a\":[1,2,3]}"), writable: false);
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() => JsonReaderAdapter.Read(stream, "a.json", cancellationToken: cancellation.Token).ToList());
    }

    [Fact]
    public void DocumentReaderJson_ReadJsonStream_TrimsLogicalSourceName() {
        const string json = "{\"agent\":{\"name\":\"OfficeIMO\"}}";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(json), writable: false);

        var chunk = Assert.Single(JsonReaderAdapter.Read(
            stream,
            sourceName: " agent.json ",
            jsonOptions: new ReaderJsonOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }));

        Assert.Equal("agent.json", chunk.Location.Path);
        Assert.Contains("$.agent.name", chunk.Text ?? string.Empty, StringComparison.Ordinal);
    }
}
