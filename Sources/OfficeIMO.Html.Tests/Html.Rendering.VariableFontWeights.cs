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

    private static IReadOnlyDictionary<string, float> Axes(OfficeFontFace face) =>
        Assert.IsAssignableFrom<IReadOnlyDictionary<string, float>>(face.VariationCoordinatesForShaping);

    private static HtmlConversionDocument CreateRangeDocument(string descriptors, string body) =>
        CreateRangeDocument(new[] { descriptors }, body);

    private static HtmlConversionDocument CreateRangeDocument(string[] rules, string body) {
        string data = Convert.ToBase64String(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "RobotoFlex.ttf")));
        return HtmlConversionDocument.Parse("<style>" + string.Concat(rules.Select(rule =>
            "@font-face{font-family:Variable;src:url('data:font/ttf;base64," + data + "');" + rule + "}"))
            + "p{font-family:Variable}</style>" + body);
    }

    private static HtmlConversionDocument CreateDocument(int weight) {
        byte[] data = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "RobotoFlex.ttf"));
        return HtmlConversionDocument.Parse("<style>@font-face{font-family:Variable;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(data) + "');font-weight:" + weight + "}p{font-family:Variable;font-weight:"
            + weight + "}</style><p>Variable weight measurement</p>");
    }
}
