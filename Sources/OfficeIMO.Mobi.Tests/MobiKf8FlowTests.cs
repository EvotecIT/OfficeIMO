using System.Buffers.Binary;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi.Tests;

public sealed class MobiKf8FlowTests {
    private const string KindleGen = "paper-observatory-huff.mobi";
    private const string Calibre = "paper-observatory-calibre.azw3";
    private static readonly XNamespace Xhtml = "http://www.w3.org/1999/xhtml";
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [Theory]
    [InlineData(KindleGen, true)]
    [InlineData(Calibre, false)]
    public void PreservesIndependentlyProducedKindleTextStylesSvgAndFontsInEpub(string fixture, bool fixedLayout) {
        using var source = File.OpenRead(Fixture(fixture));
        var imported = MobiReader.Import(source, fixture);
        Assert.Empty(imported.Report.Diagnostics);
        using var epub = new MemoryStream();
        imported.Value.Save(epub);
        epub.Position = 0;
        EpubDocument document = EpubDocument.Load(epub, new EpubLoadOptions { IncludeRawHtml = true });

        Assert.Equal("Paper Observatory", document.Title);
        EpubChapter page = Assert.Single(document.Chapters);
        Assert.Contains("At midnight the copper telescope found two quiet stars.", page.Text);
        Assert.Contains("Café visitors logged the result at dawn.", page.Text);
        XElement html = XElement.Parse(page.Html!);
        XElement head = Assert.Single(html.Elements(Xhtml + "head"));
        if (fixedLayout) {
            Assert.True(document.IsFixedLayout);
            Assert.True(page.IsFixedLayout);
            Assert.Contains(document.Metadata, item => item.Property == "rendition:orientation" && item.Value == "landscape");
            XElement viewport = Assert.Single(head.Elements(Xhtml + "meta"), element => (string?)element.Attribute("name") == "viewport");
            Assert.Equal("width=640, height=480", (string?)viewport.Attribute("content"));
        }

        epub.Position = 0;
        EpubPublication reopened = EpubPublication.Load(epub);
        if (fixedLayout) Assert.Equal("rtl", reopened.PageProgressionDirection);

        byte[] sourceFont = File.ReadAllBytes(Fixture("OfficeIMOBaselineSans-Regular.ttf"));
        var font = Assert.Single(reopened.Manifest, item => item.MediaType == "font/ttf");
        Assert.Equal(sourceFont, reopened.GetResourceBytes(font.Id));
        string[] styles = head.Elements(Xhtml + "link")
            .Where(element => (string?)element.Attribute("rel") == "stylesheet")
            .Select(element => (string)element.Attribute("href")!)
            .Select(href => Assert.Single(reopened.Manifest, item => item.MediaType == "text/css" && item.Href == href))
            .Select(item => Encoding.UTF8.GetString(reopened.GetResourceBytes(item.Id)))
            .ToArray();
        Assert.Contains(styles, css => css.Contains("@font-face") && css.Contains("url(\"" + font.Href + "\")"));
        if (fixedLayout) {
            Assert.Contains(styles, css => css.Contains("#heading") && css.Contains("#233447") &&
                css.Contains("position: absolute"));
            Assert.Contains(html.Descendants(Xhtml + "h1"), element => (string?)element.Attribute("id") == "heading");
            Assert.Contains(html.Descendants(Xhtml + "p"), element => (string?)element.Attribute("class") == "caption");
        }

        XElement image = Assert.Single(html.Descendants(Xhtml + "img"));
        Assert.Equal("Two stars on a dark chart", (string?)image.Attribute("alt"));
        var graphic = Assert.Single(reopened.Manifest, item => item.Href == (string?)image.Attribute("src"));
        Assert.Equal("image/svg+xml", graphic.MediaType);
        XElement artwork = XElement.Parse(Encoding.UTF8.GetString(reopened.GetResourceBytes(graphic.Id)));
        Assert.Equal(Svg + "svg", artwork.Name);
        Assert.Equal("en", (string?)artwork.Attribute(XNamespace.Xml + "lang"));
        Assert.Equal("0 0 240 120", (string?)artwork.Attribute("viewBox"));
        Assert.Collection(artwork.Elements(Svg + "circle"),
            first => Assert.Equal("60", (string?)first.Attribute("cx")),
            second => Assert.Equal("168", (string?)second.Attribute("cx")));
    }

    [Fact]
    public void RefusesKindleTextWhenACdicPhraseLeavesItsRecord() {
        byte[] bytes = File.ReadAllBytes(Fixture(KindleGen));
        int recordCount = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(76));
        int kf8 = Enumerable.Range(1, recordCount - 1).Single(record =>
            bytes.AsSpan(RecordOffset(bytes, record)).StartsWith("BOUNDARY"u8)) + 1;
        int header = RecordOffset(bytes, kf8);
        Assert.Equal(17_480, BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(header)));
        int huffIndex = BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(header + 112));
        int cdic = RecordOffset(bytes, kf8 + huffIndex + 1);
        Assert.True(bytes.AsSpan(cdic, 4).SequenceEqual("CDIC"u8));
        BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(cdic + 16), ushort.MaxValue);
        using var source = new MemoryStream(bytes, writable: false);

        var error = Assert.Throws<OfficeInvalidFileException>(() => MobiReader.Import(source, KindleGen));
        Assert.Contains("CDIC phrase offset", error.Message);
        Assert.Equal(OfficeLimitOwners.Mobi, error.Owner);
    }

    [Theory]
    [InlineData("<svg><use href=\"#missing\"/></svg>", "use", "{http://www.w3.org/1999/xlink}href")]
    [InlineData("<svg aria-labelledby=\"missing\"></svg>", "svg", "aria-labelledby")]
    public void MissingSvgIdReferenceIsReportedWithoutBreakingTheEpub(string svg, string element, string attribute) {
        const string fixture = "harbour-empty-style.azw3";
        byte[] bytes = File.ReadAllBytes(Fixture(fixture));
        ReadOnlySpan<byte> original = "<svg><![CDATA[><style>]]><style id=\"s\"/></svg>"u8;
        byte[] replacement = Encoding.ASCII.GetBytes(svg);
        int offset = bytes.AsSpan().IndexOf(original);
        Assert.True(offset >= 0);
        // Keep all original skeleton and text position offsets.
        bytes.AsSpan(offset, original.Length).Fill((byte)' ');
        replacement.AsSpan().CopyTo(bytes.AsSpan(offset));
        using var source = new MemoryStream(bytes, writable: false);

        var imported = MobiReader.Import(source, fixture);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "MOBI_SVG_CONTENT_OMITTED");
        using var epub = new MemoryStream();
        imported.Value.Save(epub);
        epub.Position = 0;
        EpubDocument document = EpubDocument.Load(epub, new EpubLoadOptions { IncludeRawHtml = true });
        EpubChapter page = Assert.Single(document.Chapters, chapter => chapter.Text.Contains("A small independent ebook"));
        XElement chapter = XElement.Parse(page.Html!);
        XElement target = Assert.Single(chapter.Descendants(Svg + element));
        Assert.Null(target.Attribute(XName.Get(attribute)));
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", name);

    private static int RecordOffset(byte[] bytes, int record) =>
        BinaryPrimitives.ReadInt32BigEndian(bytes.AsSpan(78 + record * 8));
}
