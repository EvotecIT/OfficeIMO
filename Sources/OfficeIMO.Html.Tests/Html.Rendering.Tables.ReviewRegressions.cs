using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("inline", "width")]
    [InlineData("inline", "min-width")]
    [InlineData("inline", "max-width")]
    [InlineData("inline", "height")]
    [InlineData("inline", "min-height")]
    [InlineData("inline", "max-height")]
    [InlineData("contents", "width")]
    [InlineData("contents", "min-width")]
    [InlineData("contents", "max-width")]
    [InlineData("contents", "height")]
    [InlineData("contents", "min-height")]
    [InlineData("contents", "max-height")]
    public void HtmlTableGeometry_InapplicableIntrinsicDimensionsDoNotRejectNoLoss(string display, string property) {
        string html = TableGeometrySource("<div><span style='display:" + display + ";" + property + ":max-content'>Text</span></div>");
        var options = TableGeometryOptions();
        options.Fonts.Add("Arial", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('T', 'e', 'x', 't'));
        options.Fonts.Add("Arial", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()));
        options.LossPolicy = OfficeLossPolicy.Fail;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported);
        Assert.False(rendered.HasLoss);
        rendered.ThrowIfLoss();
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Text");
    }

    [Theory]
    [InlineData("flex", "before")]
    [InlineData("flex", "after")]
    [InlineData("grid", "before")]
    [InlineData("grid", "after")]
    public void HtmlTableGeometry_ContentsPseudoItemsRetainIntrinsicLossWhenBlockified(string parentDisplay, string pseudo) {
        foreach (bool nested in new[] { false, true }) {
            string html = TableGeometrySource("<style>#contents{display:contents}#contents::" + pseudo
                + "{content:'Generated';min-width:max-content}</style><div style='display:" + parentDisplay + "'>"
                + (nested ? "<span style='display:contents'>" : string.Empty) + "<span id='contents'></span>"
                + (nested ? "</span>" : string.Empty) + "</div>");
            HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

            HtmlDiagnostic diagnostic = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported);
            Assert.Contains("min-width=max-content", diagnostic.Detail);
            Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Generated");
            Assert.Throws<HtmlConversionException>(() => rendered.ThrowIfLoss());
            var strict = TableGeometryOptions();
            strict.LossPolicy = OfficeLossPolicy.Fail;
            Assert.Throws<HtmlConversionException>(() => HtmlRenderTestDriver.Render(html, strict));
        }
    }

    [Theory]
    [InlineData("block", "contents")]
    [InlineData("flex", "block")]
    public void HtmlTableGeometry_InlinePseudoDimensionsDoNotBorrowOuterFlexApplicability(string parentDisplay, string originatingDisplay) {
        string html = TableGeometrySource("<style>#contents{display:" + originatingDisplay
            + "}#contents::before{content:'Generated';min-width:max-content}</style><div style='display:"
            + parentDisplay + "'><span id='contents'></span></div>");
        var options = TableGeometryOptions();
        options.Fonts.Add("Arial", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()));
        options.LossPolicy = OfficeLossPolicy.Fail;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported);
        Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Generated");
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("width:max-content;width:100px", 100D)]
    [InlineData("width:100px;width:max-content", 90D)]
    [InlineData("width:100px!important;width:max-content", 100D)]
    [InlineData("width:max-content!important;width:100px", 90D)]
    [InlineData("width:100px;width:bogus", 100D)]
    [InlineData("width:100px;width:-10px", 100D)]
    [InlineData("width:100px;width:fit-content(auto)", 100D)]
    [InlineData("width:100px;width:fit-content()", 100D)]
    [InlineData("width:100px;width:fit-content(120px)", 90D)]
    [InlineData("width:100px;width:fit-content(calc(50px + 10%))", 90D)]
    [InlineData("width:100px;width:var(--size);--size:max-content", 90D)]
    [InlineData("width:100px;width:initial", 600D)]
    public void HtmlTableGeometry_StylesheetDimensionsPreserveCascadeAndRejectInvalidLaterValues(string declarations, double width) {
        string html = TableGeometrySource("<style>#sized{" + declarations + ";background:white}</style><div id='sized'>" + IntrinsicWidthAtoms + "</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(width, TableGeometryShape(rendered, "div#sized").Width, 3);
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("")]
    [InlineData("min-")]
    [InlineData("max-")]
    public void HtmlTableGeometry_InapplicableTableInternalAxesDoNotRejectNoLoss(string prefix) {
        string width = prefix + "width:max-content";
        string height = prefix + "height:max-content";
        string html = TableGeometrySource("<table style='width:200px'><colgroup style='" + height + "'><col style='" + height
            + "'></colgroup><thead style='" + width + "'><tr style='" + width + "'><th>Header</th></tr></thead>"
            + "<tbody style='" + width + "'><tr style='" + width + "'><td>Body</td></tr></tbody>"
            + "<tfoot style='" + width + "'><tr style='" + width + "'><td>Footer</td></tr></tfoot></table>");
        var options = TableGeometryOptions();
        options.Fonts.Add("Arial", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray()));
        options.LossPolicy = OfficeLossPolicy.Fail;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("content-box", 230D, 85D)]
    [InlineData("border-box", 200D, 100D)]
    [InlineData("", 200D, 100D)]
    public void HtmlTableGeometry_AuthoredWidthAndAutoMarginsRespectBoxSizing(string sizing, double width, double x) {
        string html = TableGeometrySource("<div style='width:400px'><table id='sized' style='width:200px;padding:10px;border:5px solid black;"
            + "border-spacing:0;margin:0 auto;background:white;" + (sizing.Length == 0 ? string.Empty : "box-sizing:" + sizing + ";")
            + "'><tr><td style='padding:0'>Sized</td></tr></table></div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());
        HtmlRenderShape table = TableGeometryShape(rendered, "table#sized");

        Assert.Equal(width, table.Width, 3);
        Assert.Equal(x, table.X, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }
}
