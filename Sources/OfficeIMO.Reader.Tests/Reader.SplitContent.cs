using System.Text;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Xml;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Content that has to stay whole and in its place when a reader splits it into chunks.</summary>
public sealed class ReaderSplitContentTests {
    [Theory]
    [InlineData("<v>AB<![CDATA[12]]>CD</v>", "AB12CD")]
    [InlineData("<v>AB<!-- note -->CD</v>", "ABCD")]
    [InlineData("<v>AB<?target data?>CD</v>", "ABCD")]
    [InlineData("<v>one <![CDATA[two]]></v>", "one two")]
    [InlineData("<v>before<b>bold</b>after</v>", "before after")]
    public void AdjacentXmlTextIsJoinedAsWritten(string xml, string expected) {
        // The limit is the exact length of the longest value, so only real characters may count.
        var options = new ReaderXmlOptions { MaxScalarLength = expected.Length };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddXmlHandler(options).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Encoding.UTF8.GetBytes(xml), "values.xml");

        Assert.Contains(result.Tables.SelectMany(static table => table.Rows), row => row.Contains(expected));
    }

    [Fact]
    public void HtmlTableBelongsToTheSectionThatHoldsIt() {
        const string html = "<h1>First</h1><p>Intro</p><h1>Second</h1><table><tr><th>City</th></tr><tr><td>Oslo</td></tr></table>" +
            "<h1>Third</h1><table><tr><th>City</th></tr><tr><td>Rome</td></tr></table>";

        IReadOnlyList<ReaderChunk> chunks = HtmlReaderAdapter.ReadContent(html).ToArray();
        AssertPlaces(chunks);
        AssertPlaces(HtmlReaderAdapter.ReadContentDocument(html, "page.html").Chunks);

        static void AssertPlaces(IReadOnlyList<ReaderChunk> chunks) => Assert.Equal(
            new[] { "First: ", "Second: Oslo", "Third: Rome" },
            chunks.Select(static chunk => chunk.Location.HeadingPath + ": " + string.Concat((chunk.Tables ?? Array.Empty<ReaderTable>()).Select(static table => table.Rows[0][0]))));
    }

    [Fact]
    public void NestedHtmlTableDoesNotMoveTheTablesAfterIt() {
        const string html = "<h1>First</h1><table><tr><th>City</th></tr><tr><td>Oslo<table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table></td></tr></table>" +
            "<h1>Second</h1><table><tr><th>City</th></tr><tr><td>Rome</td></tr></table>";

        IReadOnlyList<ReaderChunk> chunks = HtmlReaderAdapter.ReadContentDocument(html, "page.html").Chunks;

        Assert.Equal(new[] { "First", "Second" }, chunks.Select(static chunk => chunk.Location.HeadingPath));
        Assert.Equal(new[] { 2, 1 }, chunks.Select(static chunk => chunk.Tables!.Count));
        Assert.Equal("Rome", chunks[1].Tables![0].Rows[0][0]);
    }

    [Fact]
    public void HashInsideHtmlCodeIsNotAHeadingAndPipesAreNotATable() {
        const string html = "<h1>Script</h1><pre><code>echo start\n# fake\n| a | b |\n| --- | --- |\n| 1 | 2 |\n```\n# fake too\n</code></pre><h2>Next</h2><p>End</p>";

        ReaderChunk[] chunks = HtmlReaderAdapter.ReadContent(html).ToArray();

        Assert.Equal(new[] { "Script", "Script > Next" }, chunks.Select(static chunk => chunk.Location.HeadingPath));
        Assert.Contains("# fake too", chunks[0].Text);
        Assert.All(chunks, static chunk => Assert.Null(chunk.Tables));
    }
}
