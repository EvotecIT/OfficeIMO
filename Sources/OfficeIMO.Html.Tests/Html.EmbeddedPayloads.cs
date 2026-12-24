using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    // Longer than the shortest payload that stylesheet scans step over, with every kind of base64 character.
    private const string EmbeddedPayload = "data:image/png;base64,AbYz0189+/AbYz0189+/AbYz0189+/AbYz0189+/AbYz0189+/AbYz0189+/AbYz0189+/AbY=";

    [Theory]
    [InlineData("a{background:url(" + EmbeddedPayload + ")}", EmbeddedPayload)]
    [InlineData("a{background:url(\"" + EmbeddedPayload + "\")}", EmbeddedPayload)]
    [InlineData("a{background:url( '" + EmbeddedPayload + "' )}", EmbeddedPayload)]
    [InlineData("a{background:url(" + EmbeddedPayload + "/*literal)}", EmbeddedPayload + "/*literal")]
    [InlineData("a{background:url(\"" + EmbeddedPayload + "\\\")}{\")}", EmbeddedPayload + "\")}{")]
    [InlineData("a{--image:url(" + EmbeddedPayload + ");background:var(--image)}", EmbeddedPayload)]
    public void EmbeddedPayloadKeepsItsUrlAndTheRulesAfterIt(string rule, string expectedUrl) {
        string css = rule + "@media screen{p{background:url(after.png);color:rgb(1,2,3)}}";
        HtmlConversionDocument document = HtmlConversionDocument.Parse("<style>" + css + "</style><p>Text</p>");

        Assert.Equal(new[] { expectedUrl, "after.png" }, HtmlResourcePipeline.ExtractCssUrls(css));
        Assert.Contains("1, 2, 3", HtmlComputedStyleEngine.Compute(document)[document.Document.QuerySelector("p")!].GetValue("color"));
    }

    [Fact]
    public void LargeEmbeddedFontsKeepTheirDescriptorsConditionsAndFallbackOrder() {
        string first = "data:font/woff2;base64," + new string('A', 70000) + "/+0=";
        string second = "data:font/woff2;base64," + new string('A', 70000) + "/+1=";
        string css = "/* embedded */@font-face{font-family:\"One\";font-weight:400;font-weight:300 700;src:local(One), url(" + first
            + ") format('woff2'), url( '" + second + "' );unicode-range:U+41-5A}"
            + "@media print{@font-face{font-family:Two;src:url(\"" + second + "\")}}"
            + "@media (min-width:99999px){@font-face{font-family:Three;src:url(" + first + ")}}"
            // The provider reads this family differently from its text, so the provider's own source is used.
            + "@font-face{font-family:T\\77o;src:url(" + first + ")}p{color:red}";
        var options = new HtmlResourcePipelineOptions { MediaContext = HtmlCssMediaContext.Print, MediaWidth = 800, MediaHeight = 600 };

        IReadOnlyList<HtmlCssFontFaceDefinition> faces = HtmlResourcePipeline.ExtractFontFaces(css, options);

        Assert.Equal(3, faces.Count);
        Assert.Equal("One", faces[0].FamilyName);
        Assert.Equal("300 700", faces[0].Weight);
        Assert.Equal("U+41-5A", faces[0].UnicodeRange);
        Assert.Equal("local(One), url(" + first + ") format('woff2'), url( '" + second + "' )", faces[0].Source);
        Assert.Equal(new[] { first, second }, faces[0].Urls);
        Assert.Equal("Two", faces[1].FamilyName);
        Assert.Equal(new[] { second }, faces[1].Urls);
        Assert.Equal(new[] { first }, faces[2].Urls);
    }

    [Fact]
    public void ParsedDocumentsKeepTheirTextWhenLaterDocumentsReuseTheParserBuffer() {
        string Source(int index) => "<title>T" + index + "</title><style>p{--n:" + index + "}</style><!--c" + index + "--><p title='a" + index + "'>"
            + new string((char)('a' + index), 5000) + "&amp;" + index + "</p>";
        HtmlConversionDocument[] documents = Enumerable.Range(0, 12).AsParallel().AsOrdered()
            .Select(index => HtmlConversionDocument.Parse(Source(index))).ToArray();

        for (int index = 0; index < documents.Length; index++) {
            Assert.Equal("<html><head><title>T" + index + "</title><style>p{--n:" + index + "}</style><!--c" + index + "--></head><body><p title=\"a" + index
                + "\">" + new string((char)('a' + index), 5000) + "&amp;" + index + "</p></body></html>", documents[index].Document.DocumentElement!.OuterHtml);
        }
    }

    [Fact]
    public void ComputedStyleNamesIgnoreCaseExceptForCustomProperties() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>p{COLOR:rgb(1,2,3);--Accent:upper;--accent:lower;--\u017C\u00F3\u0142ty:named}</style><p>Text</p>");
        HtmlComputedStyle style = HtmlComputedStyleEngine.Compute(document)[document.Document.QuerySelector("p")!];

        Assert.Contains("1, 2, 3", style.GetValue("Color"));
        Assert.Equal(style.GetValue("color"), style.GetValue(" COLOR "));
        Assert.Equal("upper", style.GetValue("--Accent").Trim());
        Assert.Equal("lower", style.GetValue("--accent").Trim());
        Assert.Equal("named", style.GetValue("--\u017C\u00F3\u0142ty").Trim());
        Assert.Equal(string.Empty, style.GetValue("--ACCENT"));
    }

    [Fact]
    public async Task ConcurrentPdfConversionsKeepTheirOwnFontUnderASharedFamilyName() {
        byte[] Convert(string fontFile) {
            string font = System.Convert.ToBase64String(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", fontFile)));
            return HtmlConversionDocument.Parse("<style>@font-face{font-family:Shared;src:url(data:font/ttf;base64," + font
                + ")}p{font-family:Shared}</style><h1>Heading</h1><p>Shared family</p>").ToPdf(new HtmlPdfExportOptions()).ToBytes();
        }
        string[] files = { "Carlito-Regular.ttf", "RobotoFlex.ttf" };
        byte[][] alone = files.Select(Convert).ToArray();
        Assert.NotEqual(alone[0], alone[1]);

        byte[][] together = await Task.WhenAll(Enumerable.Range(0, 8).Select(index => Task.Run(() => Convert(files[index % 2]))));

        for (int index = 0; index < together.Length; index++) Assert.Equal(alone[index % 2], together[index]);
    }

    [Fact]
    public void FontFaceWithANulInItsFamilyIsRead() {
        HtmlCssFontFaceDefinition face = Assert.Single(HtmlResourcePipeline.ExtractFontFaces(
            "@font-face{font-family:\"a\0b\";src:url(x.ttf)}", new HtmlResourcePipelineOptions()));
        Assert.Equal("a\uFFFDb", face.FamilyName);
    }
}
