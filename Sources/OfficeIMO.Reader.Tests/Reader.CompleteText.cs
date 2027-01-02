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

    [Theory]
    [InlineData("<figure>Before<table><tr><th>Data</th></tr></table><div>Caption</div></figure>After", "Before|Data|Caption|After")]
    [InlineData("<form>Intro<p>Question</p>Answer<ul><li>Option</li></ul><div>First</div><div>Second</div></form>", "Intro|Question|Answer|Option|First|Second")]
    [InlineData("<figure><div>One</div><div>two</div></figure>", "One two")]
    [InlineData("<div>Before<img src=\"image.png\" alt=\"Middle\">After</div>", "Before Middle After")]
    [InlineData("<p>Before<img src=\"image.png\" alt=\"Middle\">After</p>", "Before Middle After")]
    [InlineData("<div>Before<video src=\"a.mp4\">Fallback</video>After</div><img alt=\"Alone\">", "Before Fallback After|Alone")]
    [InlineData("<ul><li>One<img alt=\"Icon\">two<h3>Title</h3>three<ul><li>Inner</li></ul>four</li></ul>", "One Icon two|Title|three|Inner|four")]
    [InlineData("<table><caption>Stock</caption><tr><th>Name <img alt=\"Yes\"></th></tr></table>Tail", "Stock|Name Yes|Tail")]
    [InlineData("<figure>a<label><b> b </b></label>c</figure>", "a b c")]
    [InlineData("<table><tr><th>Lead<blockquote>Quote<table><tr><th>Inner</th></tr></table></blockquote></th></tr></table>", "Lead Quote|Inner")]
    [InlineData("<div>a<label><b> b </b></label>c</div>", "a b c")]
    [InlineData("<div>Lead</div><button>Click</button>", "Lead|Click")]
    [InlineData("<div>Lead <button><b>Click</b> here</button><select><option>Red</option></select></div>", "Lead Click here|Red")]
    public void Html_TextIsReadOnceAndInSourceOrder(string html, string expected) {
        OfficeDocumentReadResult result = Read(html, "order.html");

        Assert.Equal(expected.Split('|'), result.GetText().Split(new[] { Environment.NewLine }, StringSplitOptions.RemoveEmptyEntries));
    }

    [Fact]
    public void Html_StrayInlineContentInAList_KeepsItsSpaces() {
        OfficeDocumentReadResult result = Read("<ul><span>one</span> <span>two</span><li>three</li></ul>", "list.html");

        Assert.Contains("one two", string.Join("\n", result.Chunks.Select(chunk => chunk.Markdown)), StringComparison.Ordinal);
    }

    [Fact]
    public void Html_TablesWithTooManyColumnsForTheirRows_StayWithinTheCellLimit() {
        // Every cell reaches down to the last row, so each row starts one column further to the right.
        OfficeDocumentReadResult staggered = Read(
            "<table><tr><th>Name</th></tr>" + string.Concat(Enumerable.Range(1, 3_000).Select(row => "<tr><td rowspan=0>v" + row + "</td></tr>")) + "</table>", "staggered.html");
        ReaderTable packed = Assert.Single(staggered.Tables);
        Assert.Equal(new[] { "Name" }, packed.Columns);
        Assert.False(packed.Truncated);
        Assert.Equal(3_000, packed.Rows.Count);
        Assert.Equal(new[] { "v3000" }, packed.Rows[2_999]);
        Assert.Contains(staggered.Diagnostics, diagnostic => diagnostic.Message.Contains("merged cells", StringComparison.Ordinal));

        OfficeDocumentReadResult wide = Read(
            "<table><tr>" + string.Concat(Enumerable.Repeat("<td>w</td>", 2_000)) + "</tr>" + string.Concat(Enumerable.Repeat("<tr><td>1</td></tr>", 1_000)) + "</table>", "wide.html");
        ReaderTable cut = Assert.Single(wide.Tables);
        Assert.True(cut.Truncated);
        Assert.Equal(1_001, cut.TotalRowCount);
        Assert.InRange(cut.Rows.Count, 1, 1_000_000 / 2_000);
        Assert.Contains(wide.Diagnostics, diagnostic => diagnostic.Message.Contains("were not read", StringComparison.Ordinal));
    }

    [Fact]
    public void PageMarkdown_BlockThatRunsPastItsTable_ShowsTheTableOnce() {
        const string tableText = "| Item | Total |\n| --- | --- |\n| Bolts | 12 |";
        ReaderLocation At(int endLine) => new() { Path = "report.md", PageNumber = 1, BlockAnchor = "stock", StartLine = 1, EndLine = endLine };
        ReaderTable Table() => new() { Columns = new[] { "Item", "Total" }, Rows = new[] { new[] { "Bolts", "12" } }, TotalRowCount = 1, Location = At(3) };
        OfficeDocumentReadResult Page(string text, int endLine) => new() {
            Pages = new[] {
                new OfficeDocumentPage {
                    Number = 1,
                    Blocks = new[] { new OfficeDocumentBlock { Id = "stock", Kind = "table", Text = text, Location = At(endLine) } },
                    Tables = new[] { Table() }
                }
            }
        };

        string extended = Assert.Single(Page(tableText + "\n\nText after the table.", 5).GetPageMarkdown()).Markdown;
        Assert.Equal(1, Occurrences(extended, "Bolts"));
        Assert.Contains("Text after the table.", extended, StringComparison.Ordinal);
        Assert.Equal(1, Occurrences(Assert.Single(Page(tableText, 3).GetPageMarkdown()).Markdown, "Bolts"));
    }

    [Fact]
    public void JsonRoundTrip_KeepsEachChunkWithItsBlockWhenSourcesShareIdentifiers() {
        ReaderChunk Chunk(string? path, bool continues) => new() {
            Id = "csv-0000", Kind = ReaderInputKind.Text, Text = "same", ContinuesPreviousChunk = continues, Location = new ReaderLocation { Path = path }
        };
        ReaderChunk[] chunks = { Chunk("a.csv", false), Chunk("b.csv", true), Chunk("c.csv", false) };
        OfficeDocumentBlock Block(string? path) => new() { Id = "csv-0000", Kind = "chunk", Text = "same", Location = new ReaderLocation { Path = path } };
        var result = new OfficeDocumentReadResult { Chunks = chunks, Blocks = new[] { Block("c.csv"), Block("b.csv"), Block(null), Block("missing.csv") } };

        OfficeDocumentReadResult restored = OfficeDocumentReadResult.Parse(result.ToJson());

        Assert.Equal(new[] { "c.csv", "b.csv", "a.csv", null }, restored.Blocks.Select(block => block.ChunkProjection?.Location.Path));
        Assert.True(restored.Blocks[1].ChunkProjection!.ContinuesPreviousChunk);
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

    [Fact]
    public void Html_LabelsOfAnInlineSvg_StayApart() {
        OfficeDocumentReadResult result = Read(
            "<p>Sales <svg><text>Mon</text><text>T<tspan>u</tspan>e</text><g><text>Wed</text></g></svg></p>", "chart.html");

        Assert.Equal("Sales Mon Tue Wed", result.GetText());
    }

    [Theory]
    [InlineData("a;b\n1,5;2,5\n3,25;4\n", "1,5", "2,5")]
    [InlineData("sep=;\na;b\n1,x;2\n", "1,x", "2")]
    [InlineData("item,size\npipe,5\" pipe\nbolt,3\n", "pipe", "5\" pipe")]
    [InlineData("\"a;b\nc\";d,t\n\"x\";y,t\nbolt;z,t\n", "x", "y,t")]
    [InlineData("Name,Note;tag\nA,\"x;1\ny;2\"\nB,\"z;3\nw;4\"\n", "A", "x;1\ny;2")]
    [InlineData("\"0,5\", x;y\n\"1,5\", a;b\n\"2,5\", bolt;d\n", "1,5", " a;b")]
    [InlineData("item,note,size\npipe, \"Be,ta\" ,7\nbolt, \"x\"y,3\n", "pipe", " Be,ta ", "7")]
    [InlineData("item,note\npipe, \"two\nlines, kept\"\nbolt,3\n", "pipe", " two\nlines, kept")]
    [InlineData("a,b,c,d\npipe,\"one\"two, \"Be,ta\" ,7\nbolt,1,2,3\n", "pipe", "onetwo", " Be,ta ", "7")]
    [InlineData("a,b,c\npipe,\"5\" pipe\" ,7\nbolt,1,2\n", "pipe", "5\" pipe ", "7")]
    [InlineData("a,b\n\"say \"hi, \"there\" or\",7\nbolt,1\n", "say \"hi, \"there\" or", "7")]
    [InlineData("item,note\npipe,\"open quote\nbolt,3\n", "pipe", "\"open quote")]
    [InlineData("item,note\npipe,\"two\nlines, kept\"\nbolt,3\n", "pipe", "two\nlines, kept")]
    public void Csv_KeepsRowsAndValues(string csv, params string[] firstRow) {
        ReaderTable table = Assert.Single(Read(csv, "data.csv").Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));

        Assert.Equal(firstRow, table.Rows[0].Select(value => value.Replace("\r\n", "\n")));
        Assert.Equal(csv.Contains("3,25", StringComparison.Ordinal) || csv.Contains("bolt", StringComparison.Ordinal) || csv.Contains("w;4", StringComparison.Ordinal) ? 2 : 1, table.Rows.Count);
    }

    [Theory]
    [InlineData("")]
    [InlineData(",\"c")]
    public void Csv_LongRowOfStrayQuotes_IsReadInOnePassUpToTheColumnLimit(string end) {
        // Looking for a closing quote again from every field would take billions of steps before the columns are counted.
        string row = string.Concat(Enumerable.Repeat("\"a\"b, ", 200_000)) + end;

        var exception = Assert.Throws<OfficeLimitExceededException>(() => Read("first,second\n" + row + "\n", "stray.csv"));

        Assert.Contains("columns", exception.Message);
    }

    [Fact]
    public void Csv_QuotedFieldLongerThanTheDetectionSample_DoesNotDecideTheDelimiter() {
        string description = "Description,a,b,c\n" + new string('x', 70_000);

        ReaderTable table = Assert.Single(Read("Name;\"" + description + "\"\nBolt;plain\n", "long.csv").Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));

        Assert.Equal(new[] { "Name", description }, table.Columns.Select(value => value.Replace("\r\n", "\n")));
        Assert.Equal(new[] { "Bolt", "plain" }, Assert.Single(table.Rows));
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

            // A last document without chunks of its own still tells callers that receive only chunks.
            File.WriteAllText(Path.Combine(folder, "b.md"), string.Empty);
            ReaderChunk last = ReaderTestReaders.All.EnumerateFolder(folder, new ReaderFolderOptions { MaxFiles = 2 }).Last();
            Assert.Contains("MaxFiles (2)", Assert.Single(last.Warnings!), StringComparison.Ordinal);
            Assert.EndsWith("b.md", last.Location.Path, StringComparison.Ordinal);
            ReaderSourceDocument[] documents = ReaderTestReaders.All.EnumerateFolderDocuments(folder, new ReaderFolderOptions { MaxFiles = 2 }).ToArray();
            Assert.Contains(documents[1].Warnings!, warning => warning.Contains("MaxFiles (2)", StringComparison.Ordinal));
        } finally { Directory.Delete(folder, recursive: true); }
    }

    [Fact]
    public void FolderRead_NamesTheTraversalLimitThatEndedTheSearchForFurtherFiles() {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-reader-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(folder, "z"));
        try {
            File.WriteAllText(Path.Combine(folder, "a.txt"), "Text");
            foreach (string name in new[] { "b.unsupported", "c.unsupported" }) File.WriteAllText(Path.Combine(folder, "z", name), "ignored");

            ReaderIngestResult result = ReaderTestReaders.All.ReadFolderDetailed(folder, new ReaderFolderOptions { MaxFiles = 1, MaxTraversalEntries = 3 });

            Assert.Equal(1, result.FilesParsed);
            string warning = Assert.Single(result.Warnings!);
            Assert.Contains("MaxTraversalEntries (3)", warning, StringComparison.Ordinal);
            Assert.DoesNotContain("Raise MaxFiles", warning, StringComparison.Ordinal);
        } finally { Directory.Delete(folder, recursive: true); }
    }
}
