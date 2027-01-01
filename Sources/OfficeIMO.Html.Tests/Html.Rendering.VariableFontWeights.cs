using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlVariableFontWeightTests {
    [Theory]
    [InlineData(400, 400)]
    [InlineData(600, 600)]
    [InlineData(700, 700)]
    [InlineData(1, 100)]
    [InlineData(1000, 1000)]
    public void CssWeightDescriptorSelectsVariableFontWeight(int weight, int selectedWeight) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateDocument(weight));
        OfficeFontFace face = Assert.Single(rendered.Fonts.Faces);
        Assert.Contains("wght=" + selectedWeight, face.Program.Fingerprint, StringComparison.Ordinal);
        Assert.Equal(weight, face.Descriptor.Weight);
    }

    [Fact]
    public void ExplicitCallerWeightOverridesCssWeightDescriptor() {
        var options = new HtmlRenderOptions();
        options.Fonts.FontVariationResolver = _ => new Dictionary<string, float> { ["wght"] = 725F };
        OfficeFontFace face = Assert.Single(HtmlRenderEngine.Render(CreateDocument(700), options).Fonts.Faces);
        Assert.Contains("wght=725", face.Program.Fingerprint, StringComparison.Ordinal);
    }

    [Fact]
    public void CssWeightPreservesOtherCallerAxes() {
        var options = new HtmlRenderOptions();
        options.Fonts.FontVariationResolver = _ => new Dictionary<string, float> { ["wdth"] = 112F };
        OfficeFontFace face = Assert.Single(HtmlRenderEngine.Render(CreateDocument(600), options).Fonts.Faces);
        Assert.Contains("wght=600", face.Program.Fingerprint, StringComparison.Ordinal);
        Assert.Contains("wdth=112", face.Program.Fingerprint, StringComparison.Ordinal);
    }

    [Fact]
    public void AutomaticCssWeightProducesTheExplicitWeightPdf() {
        HtmlConversionDocument source = CreateDocument(700);
        var explicitOptions = new HtmlPdfExportOptions();
        explicitOptions.Fonts.FontVariationResolver = _ => new Dictionary<string, float> { ["wght"] = 700F };
        Assert.Equal((source.ToPdf(new HtmlPdfExportOptions())).ToBytes(), (source.ToPdf(explicitOptions)).ToBytes());
    }

    [Fact]
    public void DescriptorRangesServeEachStyleTheTextUses() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument(
            "font-weight:900 200;font-stretch:75% 125%;font-style:oblique 0deg 10deg",
            "<p style='font-weight:300'>Light</p><p style='font-weight:650;font-stretch:condensed'>Condensed</p>"
            + "<p style='font-weight:1000'>Black</p><p style='font-style:italic'>Slanted</p>"
            + "<svg width='200' height='40'><g font-family='Variable' font-weight='850'><text y='20'>Drawn</text></g></svg>"
            + "<p style='font-weight:500;display:none'>Hidden</p>"));

        Assert.Equal(new[] { (300, 100D, 0F), (650, 75D, 0F), (900, 100D, 0F), (400, 100D, -10F), (850, 100D, 0F) },
            rendered.Fonts.Faces.Select(face => (face.Descriptor.Weight, face.Descriptor.StretchPercent, Axes(face)["slnt"])));
        Assert.All(rendered.Fonts.Faces, face => {
            Assert.Equal(face.Descriptor.Weight, Axes(face)["wght"]);
            Assert.Equal(face.Descriptor.StretchPercent, Axes(face)["wdth"]);
        });
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceInvalid);
    }

    [Fact]
    public void DescriptorRangeProducesThePdfOfSeparateWeightRules() {
        const string body = "<p style='font-weight:300'>Light</p><p style='font-weight:800'>Heavy</p>";
        byte[] range = CreateRangeDocument("font-weight:100 1000", body).ToPdf(new HtmlPdfExportOptions()).ToBytes();
        byte[] separate = CreateRangeDocument(new[] { "font-weight:300", "font-weight:800" }, body).ToPdf(new HtmlPdfExportOptions()).ToBytes();
        Assert.Equal(separate, range);
    }

    [Fact]
    public void ContainerQueryWeightIsPreparedFromTheDescriptorRange() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-weight:100 1000",
            "<style>.row{display:flex}.box{flex:0 0 200px;container-type:inline-size}@container (max-width:250px){p{font-weight:850}}</style>"
            + "<div class='row'><div class='box'><p>Narrow</p></div></div>"));
        HtmlRenderText text = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("Narrow"));
        Assert.Equal(850, text.FontDescriptor.Weight);
        Assert.Contains(rendered.Fonts.Faces, face => face.Descriptor.Weight == 850 && Axes(face)["wght"] == 850F);
    }

    [Theory]
    [InlineData("<select><option selected label='Label'></option></select>")]
    [InlineData("<textarea placeholder='Hint'></textarea>")]
    [InlineData("<input type='file'>")]
    [InlineData("<p style='opacity:0'>Transparent</p>")]
    [InlineData("<p style='width:10ch'></p>")]
    public void TextWithoutPaintedTextNodesPreparesItsWeight(string body) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-weight:100 1000",
            "<style>select,textarea,input,p{font-family:Variable;font-weight:850}</style>" + body));
        Assert.Contains(rendered.Fonts.Faces, face => face.Descriptor.Weight == 850);
    }

    [Fact]
    public void ContainerQueryWeightUsesTheLaterOfTwoMatchingRules() {
        // The first rule serves no text until the container query applies, and then both match weight 400.
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument(
            new[] { "font-weight:400 900;font-stretch:100%", "font-weight:100 900;font-style:oblique 0deg 10deg" },
            "<style>p{font-weight:300}.row{display:flex}.box{flex:0 0 200px;container-type:inline-size}"
            + "@container (max-width:250px){p{font-weight:400}}</style><div class='row'><div class='box'><p>Narrow</p></div></div>",
            "RobotoFlex.ttf", "AdobeVFPrototype-Subset.otf"));
        OfficeFontFace face = Assert.Single(rendered.Fonts.Faces, face => face.Descriptor.Weight == 400);
        Assert.False(Axes(face).ContainsKey("slnt"));
    }

    [Fact]
    public void ContainerQueryWeightReportsAnUnavailableLaterRule() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-weight:100 900",
            "<style>@font-face{font-family:Variable;src:url('data:font/ttf;base64,AAAA');font-weight:850}"
            + ".row{display:flex}.box{flex:0 0 200px;container-type:inline-size}@container (max-width:250px){p{font-weight:850}}</style>"
            + "<div class='row'><div class='box'><p>Narrow</p></div></div>"));
        HtmlDiagnostic unavailable = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
        Assert.Equal(OfficeDiagnosticSeverity.Warning, unavailable.Severity);
    }

    [Theory]
    [InlineData("<i>Italic</i> normal")]
    [InlineData("normal <i>Italic</i>")]
    public void ItalicTextUsesTheObliqueInstanceNearest14Degrees(string body) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-style:oblique 5deg 20deg", "<p>" + body + "</p>"));
        Assert.True(rendered.Fonts.TryResolveFaceForText("I", "Variable", out OfficeFontFace? face,
            new OfficeFontFaceDescriptor(400, 100D, OfficeFontSlant.Italic)));
        Assert.Equal(14D, face!.Descriptor.ObliqueAngleDegrees);
    }

    [Fact]
    public void NextBestRuleSuppliesAWeightWhenTheBestRuleHasNoUsableSource() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-weight:100 600",
            "<style>@font-face{font-family:Variable;src:url('data:font/ttf;base64,AAAA');font-weight:700 900}</style><p style='font-weight:850'>Heavy</p>"));
        Assert.Contains(rendered.Fonts.Faces, face => face.Descriptor.Weight == 600);
    }

    [Fact]
    public void RuleWithTheMissingCharacterSuppliesItAtTheRequestedWeight() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument(new[] { "font-weight:100 900", "font-weight:100 800" },
            "<p style='font-weight:850'>N</p>", "AdobeVFPrototype-Subset.otf", "RobotoFlex.ttf"));
        Assert.True(rendered.Fonts.TryResolveFaceForText("N", "Variable", out OfficeFontFace? face, new OfficeFontFaceDescriptor(850)));
        Assert.Equal(800, face!.Descriptor.Weight);
    }

    [Theory]
    [InlineData("p::first-letter{font-stretch:75%}", 850, 75D)]
    [InlineData("p::first-line{font-stretch:75%}", 850, 75D)]
    [InlineData("p::first-line{font-stretch:75%}p::first-letter{font-weight:300}", 300, 75D)]
    public void FirstLetterAndFirstLineCombineWithTheInlineTextStyle(string css, int weight, double stretch) {
        AssertFirstText(css, "<p><span style='font-weight:850'>Hello</span></p>", weight, stretch);
        AssertFirstText(css + "p::before{content:'Hello';font-weight:850}", "<p></p>", weight, stretch);
    }

    [Theory]
    [InlineData(500)]
    [InlineData(850)]
    public void ContentWidthUsesTheWeightThatIsDrawn(int weight) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-weight:100 1000",
            "<p style='display:flex;overflow-wrap:anywhere;font-weight:" + weight + "'><span>Budget</span></p><p>Regular</p><p style='font-weight:700'>Bold</p>"));
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Budget");
    }

    private static void AssertFirstText(string css, string body, int weight, double stretch) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-weight:100 1000;font-stretch:75% 125%",
            "<style>" + css + "</style>" + body));
        HtmlRenderText first = rendered.Pages[0].Visuals.OfType<HtmlRenderText>().First(text => text.Text.StartsWith("H", StringComparison.Ordinal));
        Assert.Equal(new OfficeFontFaceDescriptor(weight, stretch), first.FontDescriptor);
        Assert.Contains(rendered.Fonts.Faces, face => face.Descriptor == first.FontDescriptor);
    }

    [Fact]
    public void ItalicRuleAtTheExactWidthPreparesTheRequestedWeight() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument(
            new[] { "font-weight:100 900;font-stretch:75%", "font-weight:100 900;font-style:italic" }, "<p style='font-weight:850'>Upright</p>"));
        Assert.True(rendered.Fonts.TryResolveFaceForText("U", "Variable", out OfficeFontFace? face, new OfficeFontFaceDescriptor(850)));
        Assert.Equal((850, 100D), (face!.Descriptor.Weight, face.Descriptor.StretchPercent));
    }

    [Fact]
    public void CondensedObliqueRulePreparesTheWeightOfCondensedText() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument(
            new[] { "font-weight:100 900", "font-weight:100 900;font-stretch:75%;font-style:oblique 10deg" },
            "<p style='font-stretch:75%;font-weight:850'>Condensed</p>"));
        Assert.True(rendered.Fonts.TryResolveFaceForText("C", "Variable", out OfficeFontFace? face, new OfficeFontFaceDescriptor(850, 75D)));
        Assert.Equal((850, 75D), (face!.Descriptor.Weight, face.Descriptor.StretchPercent));
    }

    [Theory]
    [InlineData("white-space:pre")]
    [InlineData("")]
    public void SpaceInAnInlineElementPreparesItsOwnWidth(string css) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-stretch:75% 125%",
            "<p>A<span style='font-stretch:75%;" + css + "'> </span>B</p>"));
        Assert.Contains(rendered.Fonts.Faces, face => face.Descriptor.StretchPercent == 75D);
    }

    [Fact]
    public void CallerBoldFontWinsOverWeightsFromTwoRules() {
        var options = new HtmlRenderOptions();
        options.Fonts.Add("Variable", ReadFont("SourceSansPro-Regular.otf"), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument(
            new[] { "font-weight:100 900", "font-weight:100 900;unicode-range:U+0041" },
            "<style>.row{display:flex}.box{flex:0 0 200px;container-type:inline-size}"
            + "@container (max-width:250px){p{font-weight:700}}</style><div class='row'><div class='box'><p>A</p></div></div>"), options);
        Assert.True(rendered.Fonts.TryResolveFaceForText("A", "Variable", out OfficeFontFace? face, new OfficeFontFaceDescriptor(700)));
        Assert.Equal(ReadFont("SourceSansPro-Regular.otf"), face!.Bytes);
    }

    [Fact]
    public void CallerFontWinsOverAWeightPreparedForAContainerQuery() {
        var options = new HtmlRenderOptions();
        options.Fonts.Add("Variable", ReadFont("SourceSansPro-Regular.otf"));
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument(new[] { "font-weight:400", "font-weight:100 900;unicode-range:U+0041" },
            "<style>p{font-weight:300}.row{display:flex}.box{flex:0 0 200px;container-type:inline-size}"
            + "@container (max-width:250px){p{font-weight:400}}</style><div class='row'><div class='box'><p>A</p></div></div>"), options);
        Assert.True(rendered.Fonts.TryResolveFaceForText("A", "Variable", out OfficeFontFace? face));
        Assert.Equal(ReadFont("SourceSansPro-Regular.otf"), face!.Bytes);
    }

    [Theory]
    [InlineData(256, false)]
    [InlineData(257, true)]
    public void StyleLimitIsReportedOnlyWhenStylesAreLeftOut(int count, bool reported) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(CreateRangeDocument("font-weight:400 900",
            "<p>" + string.Concat(Enumerable.Range(1, count).Select(weight => "<b style='font-weight:" + weight + "'>x</b>")) + "</p>"));
        Assert.Equal(reported, rendered.NativeDiagnostics.Any(item => item.Code == "FontFaceInstanceLimitExceeded"));
    }

    [Fact]
    public void LaterSourceSuppliesAWeightTheFirstSourceCannotLoad() {
        string first = Convert.ToBase64String(ReadFont("RobotoFlex.ttf")), second = Convert.ToBase64String(ReadFont("AdobeVFPrototype-Subset.otf"));
        var options = new HtmlRenderOptions();
        options.Fonts.FontProgramProvider = new FailingWeightProvider(850F);
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@font-face{font-family:Variable;font-weight:100 900;src:url(data:font/ttf;base64," + first
            + "),url(data:font/otf;base64," + second + ")}p{font-family:Variable}</style>"
            + "<p style='font-weight:300'>Light</p><p style='font-weight:850'>$</p>"), options);
        Assert.Equal(new[] { (300, true), (850, false) },
            rendered.Fonts.Faces.Select(face => (face.Descriptor.Weight, Axes(face).ContainsKey("slnt"))));
    }

    private sealed class FailingWeightProvider(float weight) : IOfficeFontProgramProvider {
        public bool TryLoad(OfficeFontProgramLoadRequest request, out OfficeFontProgramLoadResult? result) {
            result = null;
            if (request.VariationCoordinates.ContainsKey("slnt") && request.VariationCoordinates["wght"] == weight)
                throw new InvalidOperationException("This weight is not available.");
            return false;
        }
    }

    private static byte[] ReadFont(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", name));

    private static IReadOnlyDictionary<string, float> Axes(OfficeFontFace face) =>
        Assert.IsAssignableFrom<IReadOnlyDictionary<string, float>>(face.VariationCoordinatesForShaping);

    private static HtmlConversionDocument CreateRangeDocument(string descriptors, string body) =>
        CreateRangeDocument(new[] { descriptors }, body);

    private static HtmlConversionDocument CreateRangeDocument(string[] rules, string body, params string[] files) {
        return HtmlConversionDocument.Parse("<style>" + string.Concat(rules.Select((rule, index) =>
            "@font-face{font-family:Variable;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(ReadFont(files.Length == 0 ? "RobotoFlex.ttf" : files[index])) + "');" + rule + "}"))
            + "p{font-family:Variable}</style>" + body);
    }

    private static HtmlConversionDocument CreateDocument(int weight) {
        byte[] data = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "RobotoFlex.ttf"));
        return HtmlConversionDocument.Parse("<style>@font-face{font-family:Variable;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(data) + "');font-weight:" + weight + "}p{font-family:Variable;font-weight:"
            + weight + "}</style><p>Variable weight measurement</p>");
    }
}
