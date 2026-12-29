using OfficeIMO.Reader;
using OfficeIMO.Reader.Csv;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Tests;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderCompleteTextTests {
    private static OfficeDocumentReadResult Read(string content, string name, ReaderOptions? options = null) {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(content), writable: false);
        return ReaderTestReaders.All.ReadDocument(stream, name, options);
    }

    private static int Occurrences(string text, string value) => text.Split(new[] { value }, StringSplitOptions.None).Length - 1;

    [Fact]
    public void Markdown_ChunkStartingWithTable_KeepsTheTextAfterIt() {
        const string markdown = "| Item | Total |\n|---|---|\n| Bolts | 12 |\n\nText after the table.\n\n- closing item\n";

        string text = Read(markdown, "report.md").GetText();

        Assert.Equal(1, Occurrences(text, "Bolts"));
        Assert.Contains("Text after the table.", text, StringComparison.Ordinal);
        Assert.Contains("closing item", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("report.md", "| Item | Total |\n|---|---|\n| Bolts | 12 |\n\nAfter\n\n| Item | Total |\n|---|---|\n| Nuts | 7 |\n")]
    [InlineData("report.html", "<h1>Stock</h1><table><tr><th>Item</th><th>Total</th></tr><tr><td><b>Bolts</b></td><td>12</td></tr></table><p>After</p>")]
    [InlineData("report.csv", "Item,Total\nBolts,12\nNuts,7\n")]
    [InlineData("report.json", "{\"items\":[{\"name\":\"Bolts\",\"total\":12}]}")]
    [InlineData("report.txt", "First line\nsecond line\n\nLast paragraph")]
    public void GetText_IsTheSameAfterAJsonRoundTrip(string name, string content) {
        OfficeDocumentReadResult result = Read(content, name);

        Assert.Equal(result.GetText(), OfficeDocumentReadResult.Parse(result.ToJson()).GetText());
    }

    [Fact]
    public void GetText_JoinsContinuedChunksAfterAJsonRoundTrip() {
        string longLine = string.Join(" ", Enumerable.Range(1, 400).Select(number => "word" + number));

        OfficeDocumentReadResult result = Read(longLine, "long.txt", new ReaderOptions { MaxChars = 256 });

        Assert.True(result.Chunks.Count > 1);
        Assert.Equal(longLine, result.GetText());
        Assert.Equal(longLine, OfficeDocumentReadResult.Parse(result.ToJson()).GetText());
    }

    [Fact]
    public void Html_TableTextAppearsOnce() {
        const string html = "<h1>Stock</h1><table><tr><th>Item</th><th>Total</th></tr>"
            + "<tr><td><p><strong>Bolts</strong></p><ul><li>steel</li></ul></td><td>12<table><tr><td>Inner</td></tr></table></td></tr></table>"
            + "<figure><table><tr><td>Framed</td></tr></table><figcaption>Figure note</figcaption></figure>";

        OfficeDocumentReadResult result = Read(html, "stock.html");
        string text = result.GetText();

        foreach (string value in new[] { "Item", "Bolts", "steel", "Inner", "Framed", "Figure note" }) Assert.Equal(1, Occurrences(text, value));
        Assert.Equal(new[] { "Bolts steel", "12" }, result.Tables[0].Rows[0]);
        Assert.Equal(text, OfficeDocumentReadResult.Parse(result.ToJson()).GetText());
    }

    [Fact]
    public void Html_LayoutTableContentIsReadAsOrdinaryBlocks() {
        OfficeDocumentReadResult result = Read(
            "<table role=\"presentation\"><tr><td><h2>News</h2><p>Story</p></td><td>Side note</td></tr></table>", "mail.html");

        Assert.Empty(result.Tables);
        Assert.Equal(new[] { ("heading", "News"), ("paragraph", "Story"), ("paragraph", "Side note") },
            result.Blocks.Select(block => (block.Kind, block.Text)));
    }

    [Theory]
    [InlineData("<ul><li>A</li><ul><li>B</li></ul><ul><li>C</li></ul></ul>")]
    [InlineData("<ol><li>A</li><ol><li>B</li></ol><li>C</li></ol>")]
    [InlineData("<ul><ul><li>A</li></ul><li>B</li>C</ul>")]
    public void Html_ContentDirectlyInsideAList_IsKept(string html) {
        OfficeDocumentReadResult result = Read(html, "list.html");
        string markdown = string.Join("\n", result.Chunks.Select(chunk => chunk.Markdown));
        string text = result.GetText();

        foreach (string value in new[] { "A", "B", "C" }) {
            Assert.Equal(1, Occurrences(markdown, value));
            Assert.Equal(1, Occurrences(text, value));
        }
    }

    [Fact]
    public void Html_MergedCells_KeepValuesUnderTheirHeadings() {
        ReaderTable rowSpan = Assert.Single(Read(
            "<table><tr><th>Group</th><th>Value</th></tr><tr><td rowspan=2>A</td><td>12</td></tr><tr><td>23</td></tr><tr><td>B</td><td>34</td></tr></table>",
            "rows.html").Tables);
        Assert.Equal(new[] { "A", "12" }, rowSpan.Rows[0]);
        Assert.Equal(new[] { "", "23" }, rowSpan.Rows[1]);
        Assert.Equal(new[] { "B", "34" }, rowSpan.Rows[2]);

        // A row span ends with its row group.
        ReaderTable groups = Assert.Single(Read(
            "<table><thead><tr><th rowspan=9>Name</th><th colspan=2>Size</th><th>Unit</th></tr></thead>"
            + "<tbody><tr><td>Bolt</td><td>1</td><td>2</td><td>mm</td></tr><tr><td colspan=3>Total</td><td>kg</td></tr></tbody></table>",
            "groups.html").Tables);
        Assert.Equal(new[] { "Name", "Size", "Column 3", "Unit" }, groups.Columns);
        Assert.Equal(new[] { "Bolt", "1", "2", "mm" }, groups.Rows[0]);
        Assert.Equal(new[] { "Total", "", "", "kg" }, groups.Rows[1]);
    }

    [Fact]
    public void Html_WideSpanInALongTable_DoesNotAddThousandsOfEmptyColumns() {
        ReaderTable table = Assert.Single(Read(
            "<table><tr><td colspan=1000>Title</td><td>Note</td></tr>" + string.Concat(Enumerable.Repeat("<tr><td>1</td></tr>", 1_500)) + "</table>",
            "wide.html", new ReaderOptions { MaxTableRows = 1 }).Tables);

        Assert.Equal(new[] { "Title", "Note" }, table.Rows[0]);
    }

    [Theory]
    [InlineData("<tr><th scope=row>Name</th><td>Ada</td></tr><tr><th scope=row>City</th><td>London</td></tr>")]
    [InlineData("<tr><th>Name</th><td>Ada</td></tr><tr><th>City</th><td>London</td></tr>")]
    public void Html_RowHeaders_DoNotTurnTheFirstRecordIntoAHeading(string rows) {
        ReaderTable table = Assert.Single(Read("<table>" + rows + "</table>", "person.html").Tables);

        Assert.Equal(new[] { "Name", "Ada" }, table.Rows[0]);
        Assert.Equal(2, table.TotalRowCount);
    }

    [Fact]
    public void Html_TextOutsideBlocksAndLineBreaks_StayApartAndInOrder() {
        OfficeDocumentReadResult result = Read(
            "<div>First <a href=\"https://example.test/\">link</a>.<p>12<br>34</p>Third<div>Fourth<br>line</div><label>Fifth <input name=\"a\"></label></div>", "loose.html");

        Assert.Equal(new[] { "First link.", "12 34", "Third", "Fourth line", "Fifth" }, result.Blocks.Select(block => block.Text));
        Assert.All(result.Blocks, block => Assert.Equal("paragraph", block.Kind));
        Assert.Equal(result.Blocks[0].Location.SourceBlockIndex, Assert.Single(result.Links).Location.SourceBlockIndex);
    }

    [Theory]
    [InlineData("a;b\n1,5;2,5\n3,25;4\n", "1,5", "2,5")]
    [InlineData("sep=;\na;b\n1,x;2\n", "1,x", "2")]
    [InlineData("item,size\npipe,5\" pipe\nbolt,3\n", "pipe", "5\" pipe")]
    [InlineData("item,note\npipe,\"open quote\nbolt,3\n", "pipe", "\"open quote")]
    [InlineData("item,note\npipe,\"two\nlines, kept\"\nbolt,3\n", "pipe", "two\nlines, kept")]
    public void Csv_KeepsRowsAndValues(string csv, params string[] firstRow) {
        ReaderTable table = Assert.Single(Read(csv, "data.csv").Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));

        Assert.Equal(firstRow, table.Rows[0].Select(value => value.Replace("\r\n", "\n")));
        Assert.Equal(csv.Contains("3,25", StringComparison.Ordinal) || csv.Contains("bolt", StringComparison.Ordinal) ? 2 : 1, table.Rows.Count);
    }

    [Fact]
    public void Csv_ReadsWithTheDelimiterFromTheOptions() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddCsvHandler(new ReaderCsvOptions { Delimiter = ':' }).Build();
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("a:b\n1,2:3\n"), writable: false);

        ReaderTable table = Assert.Single(reader.ReadDocument(stream, "data.csv").Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));

        Assert.Equal(new[] { "1,2", "3" }, table.Rows[0]);
    }

    [Fact]
    public void FolderRead_WarnsWhenMaxFilesLeavesFilesOut() {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-reader-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            foreach (string name in new[] { "a.md", "b.md", "c.md" }) File.WriteAllText(Path.Combine(folder, name), name);
            File.WriteAllText(Path.Combine(folder, "d.unsupported"), "ignored");

            ReaderIngestResult limited = ReaderTestReaders.All.ReadFolderDetailed(folder, new ReaderFolderOptions { MaxFiles = 2 });
            Assert.Equal(2, limited.FilesParsed);
            Assert.Contains("MaxFiles (2)", Assert.Single(limited.Warnings!), StringComparison.Ordinal);
            Assert.Contains("MaxFiles (2)", Assert.Single(limited.Chunks[limited.Chunks.Count - 1].Warnings!), StringComparison.Ordinal);

            // Files that would not be read anyway do not make the read incomplete.
            Assert.Null(ReaderTestReaders.All.ReadFolderDetailed(folder, new ReaderFolderOptions { MaxFiles = 3 }).Warnings);
        } finally { Directory.Delete(folder, recursive: true); }
    }
}
