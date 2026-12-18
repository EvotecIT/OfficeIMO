using System.Buffers.Binary;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi.Tests;

public sealed class MobiPresentationRegressionTests {
    private const string FixtureName = "harbour-empty-style.azw3";
    private const string HeadPlaceholder = "<!--<style/>--><style>   </style><style type=\"text/css\" />";
    private const string Opening = "<h1 id=\"opening\">Opening Signal</h1><p>A small independent ebook <a href=\"kindle:pos:fid:0001:off:0000000000\">Read the ending</a></p>";
    private const string InlineSvg = "<svg><![CDATA[><style>]]><style id=\"s\"/></svg><style id=\"h\"/><p><a href=\"#s\">SVG marker</a> <a href=\"#h\">HTML marker</a>";
    private static readonly XNamespace Xhtml = "http://www.w3.org/1999/xhtml";
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [Fact]
    public void FontFallbackKeepsAvailableSourcesInOrder() {
        int omissions = 0;
        var styles = new Kf8ReadStyles((source, _) => source switch {
            "kindle:embed:1" => "first.ttf",
            "kindle:embed:2" => "second.otf",
            _ => null
        }, () => omissions++, CancellationToken.None);

        string css = styles.Rewrite("""
            @font-face { font-family: Harbour; src: url("kindle:embed:1") format("truetype"), url("unavailable.woff2"), url("kindle:embed:2") format("opentype"); }
            """);

        Assert.Contains("src:url(\"first.ttf\") format(\"truetype\"), url(\"second.otf\") format(\"opentype\")", css);
        Assert.DoesNotContain("unavailable", css);
        Assert.Equal(1, omissions);
    }

    [Fact]
    public void PreservesClosedParenthesesInCssCalculations() {
        var styles = new Kf8ReadStyles((_, _) => null, () => throw new InvalidOperationException("The CSS declaration was omitted."),
            CancellationToken.None);

        Assert.Contains("width:calc((100% - 2em)/2);", styles.Rewrite("p{width:calc((100% - 2em)/2)}"));
    }

    [Fact]
    public void HeadAndBodyStylesKeepMediaAndAuthoredSelectors() {
        byte[] bytes = Fixture();
        ReplacePadded(bytes, HeadPlaceholder, "<style media=\"print\">#mobi-1{display:none}</style>");
        ReplacePadded(bytes, Opening, "<h1 id=\"mobi-1\">Opening Signal</h1><p>A small independent ebook</p><style media=\"speech\">#mobi-1{color:red}</style>");

        XElement chapter = ReadOpening(bytes);
        XElement heading = Assert.Single(chapter.Descendants(Xhtml + "h1"));
        Assert.Equal("mobi-1", (string?)heading.Attribute("id"));
        var styles = chapter.Element(Xhtml + "head")!.Elements(Xhtml + "style").ToArray();
        Assert.Collection(styles,
            print => AssertStyle(print, "print", "display:none"),
            speech => AssertStyle(speech, "speech", "color:red"));

        static void AssertStyle(XElement style, string media, string property) {
            Assert.Equal(media, (string?)style.Attribute("media"));
            Assert.Contains("#mobi-1{" + property, style.Value);
        }
    }

    [Theory]
    [InlineData("mobi-gradient", true)]
    [InlineData("1gradient", false)]
    public void InlineSvgFillTargetsTheProjectedGradient(string id, bool validSvgId) {
        byte[] bytes = Fixture();
        ReplacePadded(bytes, InlineSvg, $"""<svg><linearGradient id="{id}"/><rect fill="url(#{id})"/></svg><p><span>SVG marker</span>""");

        if (!validSvgId) {
            const string authoredRule = """a[href]{color:blue}#\31 gradient{stop-color:red}""";
            ReplacePadded(bytes, ExpandedHead, "<style>" + authoredRule + "</style>" +
                "<link rel=\"stylesheet\" href=\"kindle:flow:2\"/>");
            int start = FlowStart(bytes, 2);
            int length = FlowStart(bytes, 3) - start;
            bytes.AsSpan(start, length).Fill((byte)' ');
            Encoding.ASCII.GetBytes(authoredRule).AsSpan().CopyTo(bytes.AsSpan(start));
        }

        EpubDocument document = ReadPublication(bytes);
        XElement chapter = ReadOpening(document);
        string target = (string)Assert.Single(chapter.Descendants(Svg + "linearGradient")).Attribute("id")!;
        if (validSvgId) {
            Assert.Equal(id, target);
        } else {
            Assert.NotEqual(id, target);
            string expectedRule = "#" + target + "{stop-color:red;}";
            string embedded = Assert.Single(chapter.Descendants(Xhtml + "style")).Value;
            EpubResource style = Assert.Single(document.Resources, item => item.Id == "flow-2");
            string linked = Encoding.UTF8.GetString(style.Bytes!);
            Assert.Contains(expectedRule, embedded);
            Assert.Contains(expectedRule, linked);
            Assert.Contains("a[href]{color:blue;", embedded);
            Assert.Contains("a[href]{color:blue;", linked);
        }
        string? fill = (string?)Assert.Single(chapter.Descendants(Svg + "rect")).Attribute("fill");
        Assert.Equal("url(\"#" + target + "\")", fill);
    }

    [Fact]
    public void DuplicateIdsInSeparateInlineSvgsDoNotPreventSaving() {
        byte[] bytes = Fixture();
        ReplacePadded(bytes, InlineSvg, "<svg id=\"mobi-logo\"/><svg id=\"mobi-logo\"/><p>SVG marker");
        XElement chapter = ReadOpening(bytes);
        var graphics = chapter.Descendants(Svg + "svg").ToArray();
        Assert.Equal(2, graphics.Length);
        Assert.Single(graphics, element => (string?)element.Attribute("id") == "mobi-logo");
    }

    [Fact]
    public void PercentEncodedLinkTargetsTheAuthoredIdAfterSave() {
        byte[] bytes = Fixture();
        ReplacePadded(bytes, Opening, "<h1 id=\"part%20one\">Opening Signal</h1><p>A small independent ebook <a href=\"#part%2520one\">Back</a></p>");
        XElement chapter = ReadOpening(bytes);
        Assert.Equal("part%20one", (string?)Assert.Single(chapter.Descendants(Xhtml + "h1")).Attribute("id"));
        var link = Assert.Single(chapter.Descendants(Xhtml + "a"), element => element.Value == "Back");
        Assert.Equal("#part%2520one", (string?)link.Attribute("href"));
    }

    [Fact]
    public void EncodedFragmentDoesNotMatchTheLiteralPercentDigits() {
        byte[] bytes = Fixture();
        ReplacePadded(bytes, Opening, "<h1 id=\"part!\">Opening Signal</h1><p id=\"part%21\">A small independent ebook <a href=\"#part%21\">Back</a></p>");
        XElement chapter = ReadOpening(bytes);
        var link = Assert.Single(chapter.Descendants(Xhtml + "a"), element => element.Value == "Back");
        var target = EpubReference.Resolve("chapter.xhtml", (string)link.Attribute("href")!);
        Assert.Equal("part!", target.Fragment);
    }

    [Fact]
    public void ReferencedInvalidCssFlowHasOneEncodingFindingAndIsNotReportedAsUnreferenced() {
        byte[] bytes = Fixture();
        const string link = "<link rel=\"stylesheet\" href=\"kindle:flow:1\"/>";
        ReplacePadded(bytes, ExpandedHead, link + link);
        bytes[FlowStart(bytes, 1)] = 0xff;

        using var source = new MemoryStream(bytes, writable: false);
        var imported = EpubImport.Import(source, FixtureName);
        var encoding = Assert.Single(imported.Report.Diagnostics, item => item.Code == "MOBI_FLOW_ENCODING_OMITTED");
        Assert.Equal("flow-1", encoding.Location);
        Assert.DoesNotContain(imported.Report.Diagnostics, item => item.Code == "MOBI_FLOWS_OMITTED" && item.Location == "1");
    }

    private static string ExpandedHead => HeadPlaceholder + new string(' ', 20) + "\n" + new string(' ', 45);

    private static XElement ReadOpening(byte[] bytes) => ReadOpening(ReadPublication(bytes));

    private static XElement ReadOpening(EpubDocument document) {
        EpubChapter page = Assert.Single(document.Chapters, chapter => chapter.Text.Contains("A small independent ebook"));
        return XElement.Parse(page.Html!);
    }

    private static EpubDocument ReadPublication(byte[] bytes) {
        using var source = new MemoryStream(bytes, writable: false);
        using var epub = new MemoryStream();
        EpubImport.Import(source, FixtureName).Value.Save(epub);
        epub.Position = 0;
        return EpubDocument.Load(epub, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
    }

    private static int FlowStart(byte[] bytes, int flow) {
        int header = RecordOffset(bytes, 0);
        int fdst = RecordOffset(bytes, ReadNumber(bytes, header + 192));
        int ranges = fdst + ReadNumber(bytes, fdst + 4);
        return RecordOffset(bytes, 1) + ReadNumber(bytes, ranges + flow * 8);
    }

    private static void ReplacePadded(byte[] bytes, string original, string replacement) {
        byte[] source = Encoding.ASCII.GetBytes(original);
        byte[] target = Encoding.ASCII.GetBytes(replacement);
        int offset = bytes.AsSpan().IndexOf(source);
        Assert.True(offset >= 0);
        Assert.True(target.Length <= source.Length);
        bytes.AsSpan(offset, source.Length).Fill((byte)' ');
        target.AsSpan().CopyTo(bytes.AsSpan(offset));
    }

    private static int RecordOffset(byte[] bytes, int record) => ReadNumber(bytes, 78 + record * 8);
    private static int ReadNumber(byte[] bytes, int offset) => BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(offset));

    private static byte[] Fixture() => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", FixtureName));
}
