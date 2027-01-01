using OfficeIMO.Drawing;
using OfficeIMO.Email;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader.OpenDocument;
using OfficeIMO.Reader.Email;
using OfficeIMO.Reader.Json;
using OfficeIMO.Reader.Markdown;
using System.IO.Compression;
using System.Text;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Content that has to reach the caller when the name says nothing, a record is damaged or a table is long.</summary>
[Collection("ReaderRegistryNonParallel")]
public sealed class ReaderContentLossTests {
    private const string Mailbox = "From ann@example.com Tue Dec 29 10:00:00 2026\nFrom: ann@example.com\nTo: bob@example.com\nSubject: First\n\nFirst body\n\n" +
        "From bob@example.com Tue Dec 29 11:00:00 2026\nFrom: bob@example.com\nTo: ann@example.com\nSubject: Second\n\nSecond body\n";

    [Theory]
    [InlineData(null)]
    [InlineData("upload.bin")]
    public void UnnamedImageAndCompressedArchiveReachTheirHandlers(string? name) {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Blue));
        OfficeDocumentReadResult image = ReaderTestReaders.All.ReadDocument(png, name);
        Assert.Equal("image/png", Assert.Single(image.Assets).MediaType);
        Assert.Contains(image.Diagnostics, item => item.Code == "input-kind-detected");

        OfficeDocumentReadResult archive = ReaderTestReaders.All.ReadDocument(GZip(Tar("notes.txt", "Archived text")), name);
        Assert.Equal(ReaderInputKind.Zip, archive.Kind);
        Assert.Contains(archive.Chunks, chunk => chunk.Text.Contains("Archived text"));
    }

    [Fact]
    public void UnnamedCompressedFileIsReadByItsContent() {
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(GZip(Encoding.UTF8.GetBytes("{\"city\":\"Oslo\"}")));
        Assert.Contains(result.Chunks, chunk => chunk.Kind == ReaderInputKind.Json && chunk.Text.Contains("Oslo"));
    }

    [Fact]
    public void TarIsNotMistakenForThePdfItBeginsWith() {
        ReaderDetectionResult detection = ReaderTestReaders.All.Detect(Tar("first.pdf", "%PDF-1.7 first member"));
        Assert.Equal(ReaderInputKind.Zip, detection.Kind);
        Assert.Equal("application/x-tar", detection.MediaType);
    }

    [Fact]
    public void RecognizedFormatWithoutAHandlerIsUnsupportedInsteadOfText() {
        byte[] heic = new byte[] { 0, 0, 0, 24 }.Concat(Encoding.ASCII.GetBytes("ftypheic\0\0\0\0mif1heic")).Concat(new byte[64]).ToArray();
        var error = Assert.Throws<NotSupportedException>(() => ReaderTestReaders.All.ReadDocument(heic, "photo.heic"));
        Assert.Contains("image/heic", error.Message);
    }

    [Theory]
    [InlineData("[2026-12-29 10:00:00] Service started\n[2026-12-29 10:00:05] Ready", "Ready")]
    [InlineData("[1] Smith, J. (2024). A reference.\n[2] Kowalska, A. (2025).", "Kowalska")]
    [InlineData("<not really xml, just a note about a < b", "just a note")]
    [InlineData("<see the note> about the budget", "about the budget")]
    [InlineData("<see note = \"draft\", then the budget", "then the budget")]
    [InlineData("<see note=\"draft\"", "draft")]
    [InlineData("1.\n\nIt was a bright cold day in April and the clocks were striking thirteen across the town.", "bright cold day")]
    [InlineData("[1]\nSmith, J. A reference.", "Smith")]
    public void ProseThatOpensWithABracketStaysText(string text, string expected) {
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(text));
        Assert.Equal(ReaderInputKind.Text, result.Kind);
        Assert.Contains(expected, result.GetText());
    }

    [Theory]
    [InlineData("{\"name\":\"Ann\",\"items\":[1,2]}")]
    [InlineData("[ // comment\n 1, 2, ]")]
    [InlineData("{\"id\":1}\n{\"id\":2}\n")]
    [InlineData("[1]\n2")]
    [InlineData("[1]\n\"two\"\nnull")]
    [InlineData("{\"cut\": [1, 2, {\"inside\": \"a val")]
    public void JsonIsStillDetectedFromContent(string text) =>
        Assert.Equal(ReaderInputKind.Json, ReaderTestReaders.All.Detect(Encoding.UTF8.GetBytes(text)).Kind);

    [Fact]
    public void UnnamedMailboxKeepsEveryMessage() {
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Encoding.ASCII.GetBytes(Mailbox));
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("First body"));
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Second body"));
    }

    [Theory]
    [InlineData("events.jsonl")]
    [InlineData("events.ndjson")]
    [InlineData("events.json")]
    [InlineData(null)]
    public void JsonLinesReadAsRecordsAndADamagedLineStaysReadable(string? name) {
        const string source = "{\"id\":1,\"city\":\"Oslo\"}\r\n\r\n{\"id\":2,\"city\":\"Lodz\"}\r\n{\"id\":3,\"city\":\"Rome\"\r\n{\"id\":4,\"city\":\"Bonn\"}";
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(source), name);
        string[][] rows = result.Tables.SelectMany(table => table.Rows).Select(row => row.ToArray()).ToArray();
        Assert.Contains(rows, row => row.SequenceEqual(new[] { "$[1].city", "string", "Lodz" }));
        Assert.Contains(rows, row => row.SequenceEqual(new[] { "$[2]", "invalid", "{\"id\":3,\"city\":\"Rome\"" }));
        Assert.Contains(rows, row => row.SequenceEqual(new[] { "$[3].city", "string", "Bonn" }));
        Assert.Contains(result.Chunks, chunk => chunk.Warnings?.Any(warning => warning.Contains("first on line 4")) == true);
    }

    [Theory]
    [InlineData("events.jsonl")]
    [InlineData("events.json")]
    [InlineData(null)]
    public void JsonNodeLimitCoversAllRecords(string? name) {
        var reader = new OfficeDocumentReaderBuilder().AddJsonHandler(new ReaderJsonOptions { MaxNodes = 5 }).Build();
        OfficeDocumentReadResult result = reader.ReadDocument(Encoding.UTF8.GetBytes("{\"a\":1}\n{\"a\":2}\n{\"a\":3}"), name);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains(nameof(ReaderJsonOptions.MaxNodes)));
        Assert.Contains("{\"a\":1}\n{\"a\":2}\n{\"a\":3}", result.Chunks.Select(chunk => chunk.Text));
    }

    [Fact]
    public void RecordWithAnUndecodableStringIsDamagedAloneAndCountsOnceTowardsTheLimit() {
        byte[] lines = Encoding.UTF8.GetBytes("{\"a\":1}\n{\"name\":\"Jos?\"}\n[\n{\"half\":\"\\ud83d\"}\n{\"b\":2}");
        lines[Array.IndexOf(lines, (byte)'?')] = 0xE9;
        // Two nodes for each valid record and one for each damaged one.
        var reader = new OfficeDocumentReaderBuilder().AddJsonHandler(new ReaderJsonOptions { MaxNodes = 7 }).Build();
        OfficeDocumentReadResult result = reader.ReadDocument(lines, "events.jsonl");
        var rows = result.Tables.SelectMany(table => table.Rows).ToArray();
        Assert.Equal(new[] { "$[0].a", "$[1]", "$[2]", "$[3]", "$[4].b" }, rows.Select(row => row[0]));
        Assert.Equal(3, rows.Count(row => row[1] == "invalid"));
    }

    [Theory]
    [InlineData("[1]", 2)]
    [InlineData("[true]", 3)]
    public void UnnamedJsonIsRecognizedWhenTheInspectedPartEndsInAScalar(string json, int inspected) =>
        Assert.Equal(ReaderInputKind.Json, ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(json), options: new ReaderOptions { DetectionMaxProbeBytes = inspected }).Kind);

    [Fact]
    public void DeclaredJsonLinesKeepADamagedFirstRecord() {
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes("{\"id\":\n{\"id\":2}"), "events.jsonl");
        string[][] rows = result.Tables.SelectMany(table => table.Rows).Select(row => row.ToArray()).ToArray();
        Assert.Contains(rows, row => row.SequenceEqual(new[] { "$[0]", "invalid", "{\"id\":" }));
        Assert.Contains(rows, row => row.SequenceEqual(new[] { "$[1].id", "number", "2" }));
    }

    [Theory]
    [InlineData("{\"id\":1} // note")]
    [InlineData("{\"id\":1}\n/* note */")]
    public void UnnamedJsonMayEndWithAComment(string source) =>
        Assert.Equal(ReaderInputKind.Json, ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(source), null).Kind);

    [Theory]
    [InlineData("utf-16", "utf-16")]
    [InlineData("iso-8859-1", "iso-8859-1")]
    public void DamagedXmlKeepsItsTextInItsOwnEncoding(string declared, string actual) {
        byte[] bytes = Encoding.GetEncoding(actual).GetBytes("<?xml version=\"1.0\" encoding=\"" + declared + "\"?><a>caf\u00e9</b>");
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(bytes, "damaged.xml");
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("<a>caf\u00e9</b>"));
    }

    [Fact]
    public void SelectedSheetRangeEndsWithTheStoredRows() {
        using var spreadsheet = OdsDocument.Create();
        OdsSheet sheet = spreadsheet.AddSheet("Data");
        sheet.Cell(0, 0).SetString("Name");
        sheet.Cell(1, 0).SetString("First");
        var reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler(new ReaderOpenDocumentOptions { A1Range = "A1:A1048576" }).Build();
        ReaderTable table = Assert.Single(reader.ReadDocument(spreadsheet.ToBytes(), "range.ods").Tables);
        Assert.Equal("First", Assert.Single(table.Rows)[0]);
    }

    [Fact]
    public void StyledCellsDoNotExtendAnExcelTable() {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 1).Value("First");
        sheet.Cell(10_001, 1).Bold();
        sheet.AddTable("A1:A10001", name: "Names");
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(workbook.ToBytes(), "styled.xlsx");
        ReaderTable table = Assert.Single(result.Tables, item => item.Kind == "excel-table");
        Assert.Equal("First", table.Rows[0][0]);
        Assert.InRange(table.Rows.Count, 1, 101);
    }

    [Theory]
    [InlineData("<root note=\"")]
    [InlineData("<ns:root xmlns:ns='urn:example'\n  id = \"1\" note=\"")]
    public void UnnamedXmlIsRecognizedWhenItsOpeningTagIsLongerThanTheInspectedPart(string start) {
        string close = start.StartsWith("<ns:", StringComparison.Ordinal) ? "</ns:root>" : "</root>";
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(start + new string('x', 100_000) + "\"><item>kept</item>" + close));
        Assert.Equal(ReaderInputKind.Xml, result.Kind);
        Assert.Contains(result.Tables.SelectMany(table => table.Rows), row => row.Contains("kept"));
    }

    [Theory]
    [InlineData(5)]
    [InlineData(6)]
    [InlineData(10)]
    [InlineData(11)]
    [InlineData(12)]
    [InlineData(14)]
    public void UnnamedXmlIsRecognizedWhereverTheInspectedPartEndsInItsOpeningTag(int inspected) {
        const string xml = "<root note=\"x\"><item>kept</item></root>";
        var options = new ReaderOptions { DetectionMaxProbeBytes = inspected };
        Assert.Equal(ReaderInputKind.Xml, ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(xml), options: options).Kind);
        // The same place in the tag at the default size, after leading spaces.
        byte[] padded = Encoding.UTF8.GetBytes(new string(' ', 64 * 1024 - inspected) + xml);
        Assert.Equal(ReaderInputKind.Xml, ReaderTestReaders.All.ReadDocument(padded).Kind);
    }

    [Theory]
    [InlineData("<root/>", 6)]
    [InlineData("<root />", 7)]
    [InlineData("<root a=\"1\" />", 13)]
    public void UnnamedXmlIsRecognizedWhenTheInspectedPartEndsBeforeItsClosingBracket(string xml, int inspected) {
        var options = new ReaderOptions { DetectionMaxProbeBytes = inspected };
        Assert.Equal(ReaderInputKind.Xml, ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(xml), options: options).Kind);
    }

    [Fact]
    public void PreferredContentRecognizesAnImageBehindATextExtension() {
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
        var options = new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent };
        string path = Path.Combine(Path.GetTempPath(), "officeimo-mislabeled-" + Guid.NewGuid().ToString("N") + ".txt");
        try {
            File.WriteAllBytes(path, png);
            foreach (OfficeDocumentReadResult result in new[] { ReaderTestReaders.All.ReadDocument(png, "x.txt", options), ReaderTestReaders.All.ReadDocument(path, options) }) {
                Assert.Contains("officeimo.reader.image", result.CapabilitiesUsed);
                Assert.Contains(result.Diagnostics, value => value.Code == "input-kind-mismatch" && value.Message.Contains("image/png"));
            }
        } finally { File.Delete(path); }
    }

    [Fact]
    public void UnnamedJsonIsRecognizedWhenItsFirstStringIsLongerThanTheInspectedPart() {
        string value = new string('x', 100_000);
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes("[\n  \"" + value + "\", 7]"), null);
        Assert.Equal(ReaderInputKind.Json, result.Kind);
        Assert.Contains(result.Tables.SelectMany(table => table.Rows), row => row.SequenceEqual(new[] { "$[1]", "number", "7" }));
    }

    [Theory]
    [InlineData("broken.json", "{ \"city\": \"Oslo\", oops }", "JSON parse error")]
    [InlineData("broken.xml", "<root><city>Oslo</root>", "XML parse error")]
    public void MalformedStructuredTextKeepsItsSourceAfterTheWarning(string name, string source, string warning) {
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(source), name);
        Assert.StartsWith(warning, result.Chunks[0].Text);
        Assert.Contains(result.Chunks, chunk => chunk.Text == source);
    }

    [Fact]
    public void LongTablesAreCompleteByDefault() {
        const int count = 450;
        string[] lines = Enumerable.Range(1, count).Select(index => "Row" + index).ToArray();
        string markdown = "| Name |\n| --- |\n" + string.Join("\n", lines.Select(line => "| " + line + " |"));
        string html = "<table><tr><th>Name</th></tr>" + string.Concat(lines.Select(line => "<tr><td>" + line + "</td></tr>")) + "</table>";
        AssertComplete(ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(markdown), "rows.md"));
        AssertComplete(ReaderTestReaders.All.ReadDocument(Encoding.UTF8.GetBytes(html), "rows.html"));

        using var spreadsheet = OdsDocument.Create();
        OdsSheet sheet = spreadsheet.AddSheet("Data");
        sheet.Cell(0, 0).SetString("Name");
        for (int index = 0; index < count; index++) sheet.Cell(index + 1, 0).SetString(lines[index]);
        AssertComplete(ReaderTestReaders.All.ReadDocument(spreadsheet.ToBytes(), "rows.ods"));

        static void AssertComplete(OfficeDocumentReadResult result) {
            ReaderTable table = Assert.Single(result.Tables);
            Assert.False(table.Truncated);
            Assert.Equal("Row" + count, table.Rows[table.Rows.Count - 1][0]);
        }
    }

    [Fact]
    public void ValueFarDownASheetIsReadWithoutTheBlankRowsBeforeIt() {
        using var spreadsheet = OdsDocument.Create();
        OdsSheet sheet = spreadsheet.AddSheet("Data");
        sheet.Cell(0, 0).SetString("Name");
        sheet.Cell(1, 0).SetString("First");
        sheet.Cell(4, 0).SetString("Second");
        sheet.Cell(900_000, 0).SetString("Last");

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(spreadsheet.ToBytes(), "sparse.ods");
        ReaderTable table = Assert.Single(result.Tables);
        Assert.Equal(new[] { "First", "", "", "Second", "Last" }, table.Rows.Select(row => row[0]));
        Assert.False(table.Truncated);
        Assert.Contains(result.Chunks[0].Warnings!, warning => warning.StartsWith("899,995 rows", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("export")]
    [InlineData("export.bin")]
    public void AttachmentWithoutAUsefulNameIsReadByContent(string name) {
        OfficeDocumentReadResult result = Mail(new OfficeDocumentReaderBuilder().AddEmailHandlers().AddJsonHandler().Build(),
            name, Encoding.UTF8.GetBytes("{\"region\":\"North\"}"));
        Assert.Contains("North", Assert.Single(result.NestedDocuments, item => item.Path == "source.eml!/" + name).Document.GetText());
        Assert.Equal("1", result.Metadata.Single(item => item.Name == "AttachmentExtractionSucceeded").Value);
    }

    [Fact]
    public void UnnamedMailAttachmentFollowsTheParentOnlyPolicy() {
        byte[] nested = Encoding.ASCII.GetBytes("From: ann@example.com\r\nTo: bob@example.com\r\nSubject: Inner\r\n\r\nInner body");
        var parentOnly = new OfficeDocumentReaderBuilder().AddEmailHandlers(new ReaderEmailHandlersOptions {
            Artifacts = new ReaderEmailOptions { MessageOptions = new EmailLoadOptions { IncludeEmbeddedMessages = false } }
        }).Build();
        OfficeDocumentReadResult result = Mail(parentOnly, "forwarded", nested);
        Assert.DoesNotContain(result.Chunks, chunk => chunk.Text.Contains("Inner body"));
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_ATTACHMENT_READER_EMBEDDED_CONTENT_OMITTED");
    }

    private static OfficeDocumentReadResult Mail(OfficeDocumentReader reader, string name, byte[] content) {
        var message = EmailDocument.Create().Subject("Export");
        message.AddAttachment(new EmailAttachment { FileName = name, Content = content, ContentType = "application/octet-stream" });
        return reader.ReadDocument(message.ToBytes(), "source.eml");
    }

    private static byte[] GZip(byte[] content) {
        using var output = new MemoryStream();
        using (var gzip = new GZipStream(output, CompressionLevel.Fastest, leaveOpen: true)) gzip.Write(content, 0, content.Length);
        return output.ToArray();
    }

    private static byte[] Tar(string name, string text) {
        byte[] content = Encoding.ASCII.GetBytes(text);
        var archive = new byte[512 + 512 + 1024];
        void Put(int offset, string value) => Encoding.ASCII.GetBytes(value).CopyTo(archive, offset);
        Put(0, name);
        Put(100, "0000644\0");
        Put(108, "0000000\0");
        Put(116, "0000000\0");
        Put(124, Convert.ToString(content.Length, 8).PadLeft(11, '0') + "\0");
        Put(136, "00000000000\0");
        Put(148, "        ");
        Put(156, "0");
        Put(257, "ustar\0" + "00");
        Put(148, Convert.ToString(archive.Take(512).Sum(value => value), 8).PadLeft(6, '0') + "\0 ");
        content.CopyTo(archive, 512);
        return archive;
    }
}
