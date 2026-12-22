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
}
