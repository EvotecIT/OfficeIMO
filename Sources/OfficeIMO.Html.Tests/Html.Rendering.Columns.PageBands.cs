using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlColumns_PageBandsFillBothColumnsBeforeAdvancingThePage() {
        HtmlRenderDocument rendered = RenderColumnPageBands("<section class='page-columns'>"
            + ColumnPageBandTable() + "</section><p id='after'>AFTER</p>");

        Assert.Equal(5, rendered.Pages.Count);
        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 8).Select(index => "LONG-" + index).Append("AFTER"));
        AssertColumnPageBandFourByFour(rendered.Pages[0]);
        Assert.Equal(5, ColumnPageBandTextPage(rendered, "AFTER").PageNumber);
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Fact]
    public void HtmlColumns_PageBandsPreserveOrdinaryParagraphsAndTheirFinalLinkDestination() {
        string paragraphs = string.Concat(Enumerable.Range(1, 24).Select(index =>
            "<p><a href='#after'>FLOW-" + index.ToString("D2") + "</a></p>"));
        string html = ColumnPageBandSource("<section class='page-columns'>" + paragraphs + "</section><p id='after'>AFTER</p>");
        HtmlRenderOptions options = ColumnPageBandOptions();
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(source, HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.DisplayList, options)).Document;

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 24).Select(index => "FLOW-" + index.ToString("D2")).Append("AFTER"));
        HtmlRenderText leftStart = Assert.Single(ColumnPageBandText(rendered.Pages[0]), text => text.Text == "FLOW-01");
        HtmlRenderText rightStart = Assert.Single(ColumnPageBandText(rendered.Pages[0]), text => text.Text == "FLOW-06");
        Assert.True(leftStart.X < rendered.Pages[0].Width / 2D && rightStart.X >= rendered.Pages[0].Width / 2D);
        Assert.Equal(2, ColumnPageBandTextPage(rendered, "FLOW-11").PageNumber);
        Assert.True(ColumnPageBandTextPage(rendered, "FLOW-24").PageNumber > 1);
        foreach (HtmlRenderPage page in rendered.Pages.Where(page => ColumnPageBandText(page)
                     .Any(text => text.Text.StartsWith("FLOW-", StringComparison.Ordinal)))) {
            foreach (HtmlRenderText text in ColumnPageBandText(page).Where(text => text.Text.StartsWith("FLOW-", StringComparison.Ordinal))) {
                Assert.Equal("#after", text.LinkUri);
                Assert.True(text.X >= page.Margins.Left - 0.001D && text.X + text.Width <= page.Width - page.Margins.Right + 0.001D);
                Assert.True(text.Y + text.Height <= page.Height - page.Margins.Bottom + 0.001D);
            }
        }
        HtmlRenderPage afterPage = ColumnPageBandTextPage(rendered, "AFTER");
        HtmlRenderPage destinationPage = Assert.Single(rendered.Pages, page => page.Visuals
            .OfType<HtmlRenderNamedDestination>().Any(destination => destination.Name == "after"));
        Assert.Same(afterPage, destinationPage);
        AssertColumnPageBandNoFragmentLoss(rendered);

        byte[] bytes = source.RenderPdf(HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf, options)).Value.ToBytes();
        PdfCore.PdfReadDocument pdf = PdfCore.PdfReadDocument.Open(bytes);
        var destinations = pdf.NamedDestinations.ToDictionary(destination => destination.Name, destination => destination.PageNumber);
        var links = pdf.Pages.SelectMany(page => page.GetLinkAnnotations()).ToArray();
        Assert.Equal(24, links.Length);
        Assert.All(links, link => {
            int? target = link.DestinationPageNumber;
            if (target == null && link.DestinationName is string name && destinations.TryGetValue(name, out int? pageNumber)) target = pageNumber;
            Assert.Equal(afterPage.PageNumber, target);
        });
    }

    [Fact]
    public void HtmlColumns_PageBandsDeferAnOrphanGroupWhenNeitherPartialColumnFits() {
        HtmlRenderDocument rendered = RenderColumnPageBands("<div style='height:40px'>PRELUDE</div>"
            + "<section class='page-columns'>" + ColumnPageBandTable() + "</section><p id='after'>AFTER</p>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 8).Select(index => "LONG-" + index).Concat(new[] { "PRELUDE", "AFTER" }));
        Assert.DoesNotContain(ColumnPageBandText(rendered.Pages[0]), text => text.Text.StartsWith("LONG-", StringComparison.Ordinal));
        AssertColumnPageBandFourByFour(rendered.Pages[1]);
        Assert.Equal(6, ColumnPageBandTextPage(rendered, "AFTER").PageNumber);
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Fact]
    public void HtmlColumns_PageBandsAutoHeightAutoFillUsesTheAvailableColumnHeight() {
        string paragraphs = string.Concat(Enumerable.Range(1, 6).Select(index => "<p>AUTO-" + index + "</p>"));
        HtmlRenderDocument rendered = RenderColumnPageBands("<style>.page-columns{height:auto}</style>"
            + "<section class='page-columns'>" + paragraphs + "</section><p>AUTO-AFTER</p>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 6).Select(index => "AUTO-" + index).Append("AUTO-AFTER"));
        HtmlRenderPage first = rendered.Pages[0];
        HtmlRenderText[] text = ColumnPageBandText(first).Where(item => item.Text.StartsWith("AUTO-", StringComparison.Ordinal)
            && item.Text != "AUTO-AFTER").ToArray();
        Assert.Equal(Enumerable.Range(1, 5).Select(index => "AUTO-" + index),
            text.Where(item => item.X < first.Width / 2D).Select(item => item.Text));
        Assert.Equal(new[] { "AUTO-6" }, text.Where(item => item.X >= first.Width / 2D).Select(item => item.Text));
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Fact]
    public void HtmlColumns_PageBandsReserveTheFullHeightAfterEnteringTheSecondColumn() {
        string paragraphs = string.Concat(Enumerable.Range(1, 6).Select(index => "<p>AUTO-" + index + "</p>"));
        HtmlRenderDocument rendered = RenderColumnPageBands("<style>.page-columns{height:auto}</style>"
            + "<section class='page-columns'>" + paragraphs + "</section><p style='font-size:5px;line-height:5px'>AFTER</p>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 6).Select(index => "AUTO-" + index).Append("AFTER"));
        Assert.Equal(2, ColumnPageBandTextPage(rendered, "AFTER").PageNumber);
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Fact]
    public void HtmlColumns_PageBandsDiscoverTheNextSetAfterADeferredFullHeightSet() {
        string lines = string.Join("<br>", Enumerable.Range(1, 8).Select(index => "DEFER-" + index));
        string following = string.Concat(Enumerable.Range(1, 5).Select(index => "<p>NEXT-" + index + "</p>"));
        HtmlRenderDocument rendered = RenderColumnPageBands("<style>.page-columns{height:auto}"
            + ".short{font-size:10px;line-height:10px}</style><main><div style='height:40px'>PRELUDE</div>"
            + "<section class='page-columns'><p style='line-height:20px;orphans:4;widows:4'>" + lines + "</p></section>"
            + "<section class='page-columns short'>" + following + "</section><p>AFTER</p></main>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 8).Select(index => "DEFER-" + index)
            .Concat(Enumerable.Range(1, 5).Select(index => "NEXT-" + index)).Concat(new[] { "PRELUDE", "AFTER" }));
        Assert.All(Enumerable.Range(1, 8), index => Assert.Equal(2, ColumnPageBandTextPage(rendered, "DEFER-" + index).PageNumber));
        Assert.All(Enumerable.Range(1, 5), index => Assert.Equal(3, ColumnPageBandTextPage(rendered, "NEXT-" + index).PageNumber));
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Fact]
    public void HtmlColumns_PageBandsDiscoverReorderedFlexItemsInTheirCompletedFlowOrder() {
        string first = string.Concat(Enumerable.Range(1, 4).Select(index => "<p>FIRST-" + index + "</p>"));
        string second = string.Concat(Enumerable.Range(1, 4).Select(index => "<p>SECOND-" + index + "</p>"));
        HtmlRenderDocument rendered = RenderColumnPageBands("<style>.page-columns{height:auto}p{line-height:20px}</style>"
            + "<main style='display:flex;flex-direction:column;align-items:stretch'>"
            + "<section class='page-columns' style='order:2'>" + second + "</section>"
            + "<section class='page-columns' style='order:1'>" + first + "</section></main><p>AFTER</p>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 4).Select(index => "FIRST-" + index)
            .Concat(Enumerable.Range(1, 4).Select(index => "SECOND-" + index)).Append("AFTER"));
        HtmlRenderPage firstPage = rendered.Pages[0];
        Assert.All(ColumnPageBandText(firstPage).Where(text => text.Text.StartsWith("FIRST-", StringComparison.Ordinal)),
            text => Assert.True(text.X < firstPage.Width / 2D));
        Assert.Equal(1, ColumnPageBandTextPage(rendered, "SECOND-1").PageNumber);
        Assert.Equal(1, ColumnPageBandTextPage(rendered, "SECOND-2").PageNumber);
        Assert.Equal(2, ColumnPageBandTextPage(rendered, "SECOND-3").PageNumber);
        Assert.Equal(2, ColumnPageBandTextPage(rendered, "SECOND-4").PageNumber);
        Assert.True(Assert.Single(ColumnPageBandText(firstPage), text => text.Text == "SECOND-2").X >= firstPage.Width / 2D);
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Theory]
    [InlineData("flex", "center")]
    [InlineData("flex", "end")]
    [InlineData("grid;grid-template-columns:300px 300px", "center")]
    public void HtmlColumns_PageBandsFollowRowsThatAlignTheirItems(string display, string alignment) {
        string paragraphs = string.Concat(Enumerable.Range(1, 12).Select(index => "<p>ALIGNED-" + index + "</p>"));
        HtmlRenderDocument rendered = RenderColumnPageBands("<style>.page-columns{height:auto;width:300px}"
            + "p{line-height:20px}</style><main style='display:" + display + ";align-items:" + alignment + "'>"
            + "<section class='page-columns'>" + paragraphs + "</section><div style='height:80px'>SIBLING</div></main>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 12).Select(index => "ALIGNED-" + index).Append("SIBLING"));
        AssertColumnPageBandNoFragmentLoss(rendered);
        // The first page fills both columns before the second page starts.
        HtmlRenderText[] firstPage = ColumnPageBandText(rendered.Pages[0]).Where(text => text.Text.StartsWith("ALIGNED-", StringComparison.Ordinal)).ToArray();
        Assert.Equal(2, firstPage.Select(text => text.X).Distinct().Count());
        Assert.Equal(Enumerable.Range(1, 10).Select(index => "ALIGNED-" + index), firstPage.Select(text => text.Text));
        Assert.Equal(new[] { "ALIGNED-11", "ALIGNED-12" }, ColumnPageBandText(rendered.Pages[1]).Where(text => text.Text.StartsWith("ALIGNED-", StringComparison.Ordinal)).Select(text => text.Text));
    }

    /// <summary>Items below each other are not divided on their own, so centered columns keep their unbroken layout.</summary>
    [Fact]
    public void HtmlColumns_PageBandsDiagnoseHeightDependentVerticalAlignment() {
        HtmlRenderDocument rendered = RenderColumnPageBands("<style>.page-columns{height:auto;width:300px}p{line-height:20px}</style><main style='display:grid;align-items:center'>"
            + "<section class='page-columns'>" + string.Concat(Enumerable.Range(1, 12).Select(index => "<p>ALIGNED-" + index + "</p>")) + "</section><div>SIBLING</div></main>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 12).Select(index => "ALIGNED-" + index).Append("SIBLING"));
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PagePseudoGeometryPending
            && diagnostic.Message.Contains("vertical alignment", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlColumns_PageBandsRetainedSiblingDoesNotHideAProjectableRegion(bool changingGeometry) {
        string retained = string.Concat(Enumerable.Range(1, 12).Select(index => "<p>RETAINED-" + index + "</p>"));
        string projected = string.Concat(Enumerable.Range(1, 6).Select(index => "<p>PROJECTED-" + index + "</p>"));
        string css = "<style>.page-columns{width:300px;height:auto;flex:none;column-gap:20px}p{line-height:20px}"
            + (changingGeometry ? "@page:left{size:700px 160px;margin:20px}" : string.Empty) + "</style>";
        HtmlRenderDocument rendered = RenderColumnPageBands(css + "<main style='display:flex;gap:60px;align-items:flex-start'>"
            + "<section class='page-columns' style='height:" + (changingGeometry ? "400px" : "60px") + "'>" + retained
            + "</section><section class='page-columns'>" + projected + "</section></main>");

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 12).Select(index => "RETAINED-" + index)
            .Concat(Enumerable.Range(1, 6).Select(index => "PROJECTED-" + index)));
        HtmlRenderText[] firstPage = ColumnPageBandText(rendered.Pages[0])
            .Where(text => text.Text.StartsWith("PROJECTED-", StringComparison.Ordinal)).ToArray();
        Assert.Equal(Enumerable.Range(1, 5).Select(index => "PROJECTED-" + index),
            firstPage.Where(text => text.X < 500D).Select(text => text.Text));
        Assert.Equal(new[] { "PROJECTED-6" }, firstPage.Where(text => text.X >= 500D).Select(text => text.Text));
        if (changingGeometry) Assert.Contains(rendered.Diagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.PagePseudoGeometryPending);
    }

    [Theory]
    [InlineData(HtmlRenderMode.Continuous)]
    [InlineData(HtmlRenderMode.Paged)]
    public void HtmlColumns_PageBandsRetainTheBodyRootFormattingContext(HtmlRenderMode mode) {
        string paragraphs = string.Concat(Enumerable.Range(1, 6).Select(index => "<p>BODY-" + index + "</p>"));
        string html = ColumnPageBandSource("<style>body{column-count:2;column-fill:balance;column-gap:60px}"
            + "p{line-height:20px}</style>" + paragraphs);
        HtmlRenderOptions options = ColumnPageBandOptions();
        options.Mode = mode;
        options.UserAgentStyles = HtmlRenderUserAgentStyleMode.Document;
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html), options);

        HtmlRenderPage page = Assert.Single(rendered.Pages);
        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 6).Select(index => "BODY-" + index));
        HtmlRenderText[] text = ColumnPageBandText(page).Where(item => item.Text.StartsWith("BODY-", StringComparison.Ordinal)).ToArray();
        Assert.Equal(Enumerable.Range(1, 3).Select(index => "BODY-" + index),
            text.Where(item => item.X < page.Width / 2D).Select(item => item.Text));
        Assert.Equal(Enumerable.Range(4, 3).Select(index => "BODY-" + index),
            text.Where(item => item.X >= page.Width / 2D).Select(item => item.Text));
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Theory]
    [InlineData(HtmlRenderUserAgentStyleMode.Document)]
    [InlineData(HtmlRenderUserAgentStyleMode.Browser)]
    public void HtmlColumns_PageBandsDeferPartialColumnsThroughATransparentRoot(HtmlRenderUserAgentStyleMode userAgent) {
        string html = ColumnPageBandSource("<style>html,body{background:transparent}</style>"
            + "<div style='height:40px'>PRELUDE</div><section class='page-columns'>"
            + ColumnPageBandTable() + "</section><p id='after'>AFTER</p>");
        HtmlRenderOptions options = ColumnPageBandOptions();
        options.UserAgentStyles = userAgent;
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html), HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.DisplayList, options)).Document;

        AssertColumnPageBandTextOnce(rendered, Enumerable.Range(1, 8).Select(index => "LONG-" + index).Concat(new[] { "PRELUDE", "AFTER" }));
        Assert.DoesNotContain(ColumnPageBandText(rendered.Pages[0]), text => text.Text.StartsWith("LONG-", StringComparison.Ordinal));
        AssertColumnPageBandFourByFour(rendered.Pages[1]);
        Assert.Equal(6, ColumnPageBandTextPage(rendered, "AFTER").PageNumber);
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlColumns_PageBandsMoveAFittingAtomicImageToTheNextAvailableColumn(bool preludeOutside) {
        const string pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=";
        const string prelude = "<div style='height:40px'>IMAGE-LEAD</div>";
        string body = (preludeOutside ? prelude : string.Empty) + "<section class='page-columns'>"
            + (preludeOutside ? string.Empty : prelude)
            + "<img id='band-image' style='display:block;width:50px;height:80px' src='data:image/png;base64," + pixel + "'>"
            + "<p>IMAGE-AFTER</p></section><p id='after'>AFTER</p>";
        HtmlRenderDocument rendered = RenderColumnPageBands(body);

        AssertColumnPageBandTextOnce(rendered, new[] { "IMAGE-LEAD", "IMAGE-AFTER", "AFTER" });
        HtmlRenderPage imagePage = Assert.Single(rendered.Pages, page => EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderImage>().Any());
        HtmlRenderImage image = Assert.Single(rendered.Pages.SelectMany(page => EnumerateRenderVisuals(page.Scene)).OfType<HtmlRenderImage>());
        Assert.Equal(preludeOutside ? 2 : 1, imagePage.PageNumber);
        Assert.Equal(50D, image.Width, 3);
        Assert.Equal(80D, image.Height, 3);
        Assert.True(image.Y >= imagePage.Margins.Top - 0.001D && image.Y + image.Height <= imagePage.Height - imagePage.Margins.Bottom + 0.001D);
        Assert.Equal(!preludeOutside, image.X >= imagePage.Width / 2D);
        AssertColumnPageBandNoFragmentLoss(rendered);
    }

    private static string ColumnPageBandTable() =>
        "<table><tbody><tr style='height:150px'><td rowspan='2'><div style='line-height:20px;orphans:4;widows:4'>"
        + string.Join("<br>", Enumerable.Range(1, 8).Select(index => "LONG-" + index))
        + "</div></td></tr><tr style='height:150px'></tr></tbody></table>";

    private static string ColumnPageBandSource(string body) =>
        "<!doctype html><style>@page{size:700px 140px;margin:20px}"
        + "html,body{margin:0;background:white;font:14px/18px PageBandWitness}p{margin:0}"
        + "table{width:300px;table-layout:fixed;border-collapse:separate;border-spacing:0}"
        + "td,th{padding:0;border:0;vertical-align:top;orphans:1;widows:1}"
        + ".page-columns{column-count:2;column-fill:auto;column-gap:60px;height:400px}"
        + "</style>" + body;

    private static HtmlRenderOptions ColumnPageBandOptions() {
        var options = new HtmlRenderOptions {
            ViewportWidth = 700D, ViewportHeight = 140D,
            Margins = HtmlRenderMargins.All(0D), DefaultFontFamily = "PageBandWitness",
            SystemFontFallback = false, ResourceUrlPolicy = HtmlUrlPolicy.CreateEmbeddedResourceProfile()
        };
        string fonts = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts");
        options.Fonts.Add("PageBandWitness", File.ReadAllBytes(Path.Combine(fonts, "OfficeIMOBaselineSans-Regular.ttf")));
        options.Fonts.Add("PageBandWitness", File.ReadAllBytes(Path.Combine(fonts, "OfficeIMOBaselineSans-Bold.ttf")), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
        return options;
    }

    private static HtmlRenderDocument RenderColumnPageBands(string body) =>
        HtmlRenderEngine.Render(HtmlConversionDocument.Parse(ColumnPageBandSource(body)), HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.DisplayList, ColumnPageBandOptions())).Document;

    private static IEnumerable<HtmlRenderText> ColumnPageBandText(HtmlRenderPage page) => page.Visuals.OfType<HtmlRenderText>();

    private static HtmlRenderPage ColumnPageBandTextPage(HtmlRenderDocument rendered, string label) =>
        Assert.Single(rendered.Pages, page => ColumnPageBandText(page).Any(text => text.Text == label));

    private static void AssertColumnPageBandTextOnce(HtmlRenderDocument rendered, IEnumerable<string> labels) {
        HtmlRenderText[] text = rendered.Pages.SelectMany(ColumnPageBandText).ToArray();
        foreach (string label in labels) Assert.Single(text, item => item.Text == label);
    }

    private static void AssertColumnPageBandFourByFour(HtmlRenderPage page) {
        HtmlRenderText[] text = ColumnPageBandText(page).Where(item => item.Text.StartsWith("LONG-", StringComparison.Ordinal)).ToArray();
        Assert.Equal(Enumerable.Range(1, 4).Select(index => "LONG-" + index),
            text.Where(item => item.X < page.Width / 2D).Select(item => item.Text));
        Assert.Equal(Enumerable.Range(5, 4).Select(index => "LONG-" + index),
            text.Where(item => item.X >= page.Width / 2D).Select(item => item.Text));
        Assert.All(text, item => Assert.True(item.Y + item.Height <= page.Height - page.Margins.Bottom + 0.001D));
    }

    private static void AssertColumnPageBandNoFragmentLoss(HtmlRenderDocument rendered) =>
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment
            || diagnostic.Code == HtmlRenderDiagnosticCodes.VisualFragmentUnsupported);
}
