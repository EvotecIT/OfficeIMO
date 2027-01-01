using OfficeIMO.Reader;
using OfficeIMO.Reader.Csv;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderCsvModularTests {
    [Fact]
    public void DocumentReaderCsv_ReadTsv_TreatsQuotesAsData() {
        const string tsv = "Id\tNote\n1\t\"open\n2\tsays \"hi\"\n";
        var reader = new OfficeDocumentReaderBuilder().AddCsvHandler().Build();
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".tsv");
        File.WriteAllText(path, tsv);
        try {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(tsv), writable: false);
            foreach (OfficeDocumentReadResult result in new[] { reader.ReadDocument(path), reader.ReadDocument(stream, "notes.tsv") }) {
                ReaderTable table = Assert.Single(result.Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));
                Assert.Equal(new[] { "Id", "Note" }, table.Columns);
                Assert.Equal(new[] { "\"open", "says \"hi\"" }, table.Rows.Select(row => row[1]).ToArray());
            }
        } finally { File.Delete(path); }
    }

    [Fact]
    public void DocumentReaderCsv_UsesTheConfiguredEncodingForLegacyCsv() {
        // Excel on Polish Windows saves "CSV" in Windows-1250 without a BOM: Miasto,Łódź.
        byte[] csv = { (byte)'M', (byte)'i', (byte)'a', (byte)'s', (byte)'t', (byte)'o', (byte)'\n', 0xa3, 0xf3, (byte)'d', 0x9f, (byte)'\n' };
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".csv");
        File.WriteAllBytes(path, csv);
        try {
            var options = new ReaderOptions { TextEncoding = CodePagesEncodingProvider.Instance.GetEncoding(1250) };
            using var stream = new MemoryStream(csv, writable: false);
            foreach (IReadOnlyList<ReaderChunk> chunks in new[] {
                CsvReaderAdapter.Read(path, options).ToList(), CsvReaderAdapter.Read(stream, "cities.csv", options).ToList() }) {
                ReaderTable table = Assert.Single(chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));
                Assert.Equal("Łódź", Assert.Single(table.Rows)[0]);
                Assert.DoesNotContain(chunks, chunk => chunk.Warnings?.Count > 0);
            }

            // The warning comes before the data, so a reader that takes only the first chunk still sees it.
            Assert.Equal("csv-warning-encoding-guess", CsvReaderAdapter.Read(path).First().Id);
            Assert.Throws<DecoderFallbackException>(() =>
                CsvReaderAdapter.Read(path, new ReaderOptions { ThrowOnInvalidTextBytes = true }).ToList());
        } finally { File.Delete(path); }
    }

    [Fact]
    public void DocumentReaderCsv_ReadCsvStream_ParsesCsvIntoStructuredChunks() {
        var csv =
            "Name,Score\n" +
            "Alice,1\n" +
            "Bob,2\n";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv), writable: false);

        var chunks = CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 1,
                IncludeMarkdown = true
            }).ToList();

        Assert.NotEmpty(chunks);
        Assert.All(chunks, c => Assert.Equal(ReaderInputKind.Csv, c.Kind));
        Assert.Contains(chunks, c => (c.Location.Path ?? string.Empty).Contains("users.csv", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(chunks, c => c.Tables != null && c.Tables.Count > 0 && c.Tables[0].Columns.Contains("Name", StringComparer.Ordinal));
        Assert.Contains(chunks, c =>
            c.Tables != null &&
            c.Tables.Count > 0 &&
            c.Tables[0].ColumnProfiles.Count == 2 &&
            c.Tables[0].ColumnProfiles[1].Kind == ReaderTableColumnKind.Numeric);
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
    public void DocumentReaderCsv_ReadCsvStream_NonSeekable_EnforcesMaxInputBytes() {
        var csv =
            "Name,Role\n" +
            "Alice,Admin\n" +
            "Bob,Ops\n";
        using var stream = new NonSeekableReadStream(Encoding.UTF8.GetBytes(csv));

        var ex = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            readerOptions: new ReaderOptions { MaxInputBytes = 16 },
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 1,
                IncludeMarkdown = true
            }).ToList());

        Assert.Contains("Input exceeds MaxInputBytes", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderCsv_ReadCsvStream_NormalizesBlankHeaders() {
        var csv =
            "Name,,Role\n" +
            "Alice,,Admin\n";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv), writable: false);

        var chunk = Assert.Single(CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }));

        var table = Assert.Single(chunk.Tables!);
        Assert.Equal(3, table.Columns.Count);
        Assert.Equal("Column2", table.Columns[1]);
        Assert.Contains("Column2", chunk.Markdown ?? string.Empty, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderCsv_ReadCsvStream_DeduplicatesHeaderNames() {
        var csv =
            "Name,Name ,Role\n" +
            "Alice,Alias,Admin\n";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv), writable: false);

        var chunk = Assert.Single(CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }));

        var table = Assert.Single(chunk.Tables!);
        Assert.Equal(new[] { "Name", "Name_2", "Role" }, table.Columns);
        Assert.Contains("Name | Name_2 | Role", chunk.Text ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains("Name_2", chunk.Markdown ?? string.Empty, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderCsv_ReadCsvStream_PreservesExtraFieldsBeyondHeader() {
        var csv =
            "Name\n" +
            "Alice,10\n";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv), writable: false);

        var chunk = Assert.Single(CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }));

        var table = Assert.Single(chunk.Tables!);
        Assert.Equal(new[] { "Name", "Column2" }, table.Columns);
        var row = Assert.Single(table.Rows);
        Assert.Equal(new[] { "Alice", "10" }, row);
        Assert.Contains("Alice | 10", chunk.Text ?? string.Empty, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderCsv_ReadCsvStream_PreservesHashPrefixedHeader() {
        var csv =
            "#ID,Value\n" +
            "A,1\n";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv), writable: false);

        var chunk = Assert.Single(CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }));

        var table = Assert.Single(chunk.Tables!);
        Assert.Equal(new[] { "#ID", "Value" }, table.Columns);
        var row = Assert.Single(table.Rows);
        Assert.Equal(new[] { "A", "1" }, row);
        Assert.Contains("#ID | Value", chunk.Text ?? string.Empty, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderCsv_ReadCsvStream_HeaderOnly_EmitsSchemaChunk() {
        const string csv = "Name,Role\n";
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(csv), writable: false);

        var chunk = Assert.Single(CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }));

        var table = Assert.Single(chunk.Tables!);
        Assert.Equal(new[] { "Name", "Role" }, table.Columns);
        Assert.Empty(table.Rows);
        Assert.Equal(0, table.TotalRowCount);
        Assert.Contains("Name | Role", chunk.Text ?? string.Empty, StringComparison.Ordinal);
        Assert.DoesNotContain("CSV content produced no rows", chunk.Text ?? string.Empty, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void DocumentReaderCsv_ReadCsvStream_BlankFile_EmitsWarningChunk() {
        using var stream = new MemoryStream(Array.Empty<byte>(), writable: false);

        var chunk = Assert.Single(CsvReaderAdapter.Read(
            stream,
            sourceName: "users.csv",
            csvOptions: new ReaderCsvOptions {
                ChunkRows = 10,
                IncludeMarkdown = true
            }));

        Assert.Equal(ReaderInputKind.Csv, chunk.Kind);
        Assert.Null(chunk.Tables);
        Assert.True((chunk.Warnings?.Any(w => w.Contains("produced no rows", StringComparison.OrdinalIgnoreCase)) ?? false));
        Assert.Contains("produced no rows", chunk.Text ?? string.Empty, StringComparison.OrdinalIgnoreCase);
    }
}
