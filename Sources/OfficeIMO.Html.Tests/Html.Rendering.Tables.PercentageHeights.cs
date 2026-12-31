using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData(HtmlRenderIntentProfile.PrintPaged, 50D, 150D)]
    [InlineData(HtmlRenderIntentProfile.ScreenMediaPaged, 80D, 120D)]
    [InlineData(HtmlRenderIntentProfile.ScreenSnapshotPaged, 80D, 120D)]
    public void HtmlTablePercentageHeights_NamedProfilesUseTheirEffectiveMediaAndRetainKnownGeometry(HtmlRenderIntentProfile profile, double summaryHeight, double detailHeight) {
        string html = TableGeometrySource("<style>@media print{#summary{height:25%}#detail{height:75%}}"
            + "@media screen{#summary{height:40%}#detail{height:60%}}</style>"
            + "<table style='height:200px;width:240px;margin:0;border-spacing:0'><tr><td id='summary' style='padding:0;background:lime'>Summary</td></tr>"
            + "<tr><td id='detail' style='padding:0;background:lime'>Detail</td></tr></table><div id='next' style='height:20px;background:red'>Next</div>");
        var options = TableGeometryOptions();
        options.PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(600D / 96D), global::OfficeIMO.OfficeLength.Inches(300D / 96D));
        options.HonorCssPageRules = false;
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html),
            HtmlRenderRequest.Create(profile, options: options)).Document;

        Assert.Single(rendered.Pages);
        HtmlRenderShape Shape(string source) => Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(),
            shape => shape.Source == source && shape.Shape.FillColor.HasValue);
        Assert.Equal(summaryHeight, Shape("td#summary").Height, 3);
        Assert.Equal(detailHeight, Shape("td#detail").Height, 3);
        Assert.Equal(200D, Shape("div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("tr", false, false)]
    [InlineData("td", false, false)]
    [InlineData("tr", false, true)]
    [InlineData("td", false, true)]
    [InlineData("tr", true, true)]
    [InlineData("td", true, true)]
    public void HtmlTablePercentageHeights_DefiniteGridAllocatesRowAndCellShares(string owner, bool cssTable, bool explicitGroup) {
        string TableTag(string native, string display) => cssTable ? "div style='display:" + display + "'" : native;
        string Cell(string id, string height, string text) => cssTable
            ? "<div id='" + id + "' style='display:table-cell;padding:0;background:lime;" + (owner == "td" ? "height:" + height : "") + "'>" + text + "</div>"
            : "<td id='" + id + "' style='padding:0;background:lime;" + (owner == "td" ? "height:" + height : "") + "'>" + text + "</td>";
        string Row(string height, string cell) => cssTable
            ? "<div style='display:table-row;" + (owner == "tr" ? "height:" + height : "") + "'>" + cell + "</div>"
            : "<tr style='" + (owner == "tr" ? "height:" + height : "") + "'>" + cell + "</tr>";
        string rows = Row("25%", Cell("summary", "25%", "Summary")) + Row("75%", Cell("detail", "75%", "Detail"));
        if (explicitGroup) rows = "<" + TableTag("tbody", "table-row-group") + ">" + rows + (cssTable ? "</div>" : "</tbody>");
        string html = TableGeometrySource((cssTable ? "<div style='display:table;" : "<table style='")
            + "height:200px;width:240px;margin:0;border-spacing:0'>" + rows + (cssTable ? "</div>" : "</table>")
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(50D, TableGeometryShape(rendered, (cssTable ? "div" : "td") + "#summary").Height, 3);
        Assert.Equal(150D, TableGeometryShape(rendered, (cssTable ? "div" : "td") + "#detail").Height, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_RowAndCellRequestsUseTheLargerShare() {
        string html = TableGeometrySource("<table style='height:200px;width:240px;margin:0;border-spacing:0'>"
            + "<tr style='height:25%'><td id='summary' style='height:75%;padding:0;background:lime'>Summary</td></tr>"
            + "<tr style='height:25%'><td id='detail' style='height:10%;padding:0;background:lime'>Detail</td></tr></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(150D, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(50D, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_ContentMinimumRedistributesSharesWithoutClippingOrGrowingTheTable() {
        string html = TableGeometrySource("<table style='height:200px;width:240px;margin:0;border-spacing:0'>"
            + "<tr><td id='summary' style='height:25%;padding:0;background:lime'><div id='content' style='height:80px;background:yellow'>Summary</div></td></tr>"
            + "<tr><td id='detail' style='height:75%;padding:0;background:lime'>Detail</td></tr></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(80D, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(80D, TableGeometryShape(rendered, "div#content").Height, 3);
        Assert.Equal(120D, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("", 50D, 150D)]
    [InlineData("height:50%", 200D / 3D, 400D / 3D)]
    [InlineData("height:150px", 50D, 150D)]
    public void HtmlTablePercentageHeights_AllocateRemainingHeightToAutoRowsOrScalePercentageShares(string detailStyle, double summaryHeight, double detailHeight) {
        string html = TableGeometrySource("<table style='height:200px;width:240px;margin:0;border-spacing:0'>"
            + "<tr><td id='summary' style='height:25%;padding:0;background:lime'>Summary</td></tr>"
            + "<tr><td id='detail' style='padding:0;background:lime;" + detailStyle + "'>Detail</td></tr></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(summaryHeight, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(detailHeight, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("border-box", "border-box", 240D, 52.395D, 155.605D)]
    [InlineData("border-box", "content-box", 240D, 52.395D, 155.605D)]
    [InlineData("content-box", "border-box", 260D, 57.349D, 170.651D)]
    [InlineData("content-box", "content-box", 260D, 57.349D, 170.651D)]
    public void HtmlTablePercentageHeights_TableBoxSizingDeductsInsetsAndSpacingFromTheRowGrid(string tableSizing, string cellSizing, double tableHeight, double summaryHeight, double detailHeight) {
        string cellStyle = "padding:4px;border:1px solid navy;background:lime;box-sizing:" + cellSizing + ";";
        string html = TableGeometrySource("<table id='report' style='height:240px;width:240px;margin:0;background:white;border:5px solid black;padding:5px;border-spacing:4px;box-sizing:"
            + tableSizing + "'><tr><td id='summary' style='" + cellStyle + "height:25%'>Summary</td></tr>"
            + "<tr><td id='detail' style='" + cellStyle + "height:75%'>Detail</td></tr></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(tableHeight, TableGeometryShape(rendered, "table#report").Height, 3);
        Assert.Equal(summaryHeight, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(detailHeight, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(14D, TableGeometryShape(rendered, "td#summary").Y, 3);
        Assert.Equal(tableHeight, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_MixedNonzeroMathUsesAutoAfterVariableResolution() {
        string html = TableGeometrySource("<table style='--summary:25%;height:200px;width:240px;margin:0;border-spacing:0'>"
            + "<tr><td id='summary' style='height:75%;height:calc(var(--summary) + 10px);padding:0;background:lime'>Summary</td></tr>"
            + "<tr><td id='detail' style='height:calc(75% - 10px);padding:0;background:lime'>Detail</td></tr></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(100D, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(100D, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("tr", "0%")]
    [InlineData("td", "0%")]
    [InlineData("tr", "0px")]
    [InlineData("td", "0px")]
    [InlineData("tr", "10px - 10px")]
    [InlineData("td", "10px - 10px")]
    public void HtmlTablePercentageHeights_PureOrZeroLengthCalculatedSharesKeepTheirPercentages(string owner, string absoluteTerm) {
        string first = "height:calc(25% + " + absoluteTerm + ")";
        string second = "height:calc(75% + " + absoluteTerm + ")";
        string html = TableGeometrySource("<table style='height:200px;width:240px;margin:0;border-spacing:0'>"
            + "<tr style='" + (owner == "tr" ? first : "") + "'><td id='summary' style='padding:0;background:lime;" + (owner == "td" ? first : "") + "'>Summary</td></tr>"
            + "<tr style='" + (owner == "tr" ? second : "") + "'><td id='detail' style='padding:0;background:lime;" + (owner == "td" ? second : "") + "'>Detail</td></tr></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(50D, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(150D, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_ReusedMathKeepsEachCellsFontContext() {
        string Table(string name, int fontSize) => "<table style='height:200px;width:240px;margin:0;border-spacing:0;"
            + "font-size:" + fontSize + "px;line-height:40px'>"
            + "<tr><td id='" + name + "-summary' style='height:calc(25% + 1em - 16px);padding:0;background:lime'>Summary</td></tr>"
            + "<tr><td id='" + name + "-detail' style='height:calc(75% + 1em - 16px);padding:0;background:lime'>Detail</td></tr></table>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            TableGeometrySource(Table("first", 16) + Table("larger", 24) + Table("last", 16)), TableGeometryOptions());

        foreach (string name in new[] { "first", "last" }) {
            Assert.Equal(50D, TableGeometryShape(rendered, "td#" + name + "-summary").Height, 3);
            Assert.Equal(150D, TableGeometryShape(rendered, "td#" + name + "-detail").Height, 3);
        }
        Assert.Equal(100D, TableGeometryShape(rendered, "td#larger-summary").Height, 3);
        Assert.Equal(100D, TableGeometryShape(rendered, "td#larger-detail").Height, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("min(25%, 10px)", "max(75%, 10px)")]
    [InlineData("calc(0% + 80px)", "calc(0% + 120px)")]
    public void HtmlTablePercentageHeights_MixedComparisonAndZeroPercentageMathKeepAutoLossFree(string first, string second) {
        string html = TableGeometrySource("<table style='height:200px;width:240px;margin:0;border-spacing:0'>"
            + "<tr><td id='summary' style='height:" + first + ";padding:0;background:lime'>Summary</td></tr>"
            + "<tr><td id='detail' style='height:" + second + ";padding:0;background:lime'>Detail</td></tr></table>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(100D, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(100D, TableGeometryShape(rendered, "td#detail").Height, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlTablePercentageHeights_FixedTableCellAndColumnMixedWidthsUseTheSameAutoRule(bool column) {
        string html = TableGeometrySource("<table style='width:400px;table-layout:fixed;margin:0;border-spacing:0'>"
            + (column ? "<colgroup><col style='width:calc(25% + 20px)'><col></colgroup>" : "")
            + "<tr><td id='summary' style='padding:0;background:lime;" + (column ? "" : "width:calc(25% + 20px)") + "'>Summary</td>"
            + "<td id='detail' style='padding:0;background:lime'>Detail</td></tr></table>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(200D, TableGeometryShape(rendered, "td#summary").Width, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "td#detail").Width, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_TableRootsAndOrdinaryBlocksRetainValidMixedMath() {
        string html = TableGeometrySource("<div id='ordinary' style='width:calc(50% + 10px);background:red'>Ordinary</div>"
            + "<table id='report' style='width:calc(25% + 20px);table-layout:fixed;margin:0;border-spacing:0;background:white'>"
            + "<tr><td id='summary' style='padding:0;background:lime'>Summary</td><td id='detail' style='padding:0;background:lime'>Detail</td></tr></table>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(310D, TableGeometryShape(rendered, "div#ordinary").Width, 3);
        Assert.Equal(170D, TableGeometryShape(rendered, "table#report").Width, 3);
        Assert.Equal(85D, TableGeometryShape(rendered, "td#summary").Width, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("height:25%;height:invalid", 100D, 100D)]
    [InlineData("height:25%;height:initial", 150D, 50D)]
    public void HtmlTablePercentageHeights_InvalidDeclarationsAndCssWideResetsKeepTheEffectiveHeight(string summaryStyle, double summaryHeight, double detailHeight) {
        string html = TableGeometrySource("<table style='height:200px;width:240px;margin:0;border-spacing:0'><tr>"
            + "<td id='summary' style='padding:0;background:lime;" + summaryStyle + "'>Summary</td></tr>"
            + "<tr><td id='detail' style='height:25%;padding:0;background:lime'>Detail</td></tr></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(summaryHeight, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(detailHeight, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(200D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_IndefiniteTableKeepsLegitimateAutoSizingWithoutLoss() {
        string html = TableGeometrySource("<table style='width:240px;margin:0;border-spacing:0'><tbody><tr style='height:25%'>"
            + "<td id='summary' style='height:25%;padding:0;background:lime'>Summary</td></tr><tr style='height:75%'>"
            + "<td id='detail' style='height:75%;padding:0;background:lime'>Detail</td></tr></tbody></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(20D, TableGeometryShape(rendered, "td#summary").Height, 3);
        Assert.Equal(20D, TableGeometryShape(rendered, "td#detail").Height, 3);
        Assert.Equal(40D, TableGeometryShape(rendered, "div#next").Y, 3);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData(true, 20, 2, 200D)]
    [InlineData(false, 20, 2, 200D)]
    [InlineData(true, 60, 3, 0D)]
    [InlineData(false, 60, 3, 0D)]
    public void HtmlTablePercentageHeights_ContinuationKeepsSharesRepeatedGroupsAndFollowingGeometry(bool percentages, int followingHeight, int pages, double followingY) {
        string html = TableGeometrySource("<table style='height:400px;width:180px;margin:0;border-spacing:0'>"
            + "<thead><tr style='height:5%'><th style='padding:0'>Header</th></tr></thead><tbody>"
            + "<tr style='height:20%'><td id='body1' style='padding:0;background:lime'>Body1</td></tr>"
            + "<tr style='height:30%'><td id='body2' style='padding:0;background:lime'>Body2</td></tr>"
            + "<tr style='height:40%'><td id='body3' style='padding:0;background:lime'>Body3</td></tr></tbody>"
            + "<tfoot><tr style='height:5%'><td style='padding:0'>Footer</td></tr></tfoot></table>"
            + "<div id='next' style='height:" + followingHeight + "px;background:red;break-inside:avoid'>Next</div>");
        if (!percentages) html = html.Replace("height:5%", "height:20px").Replace("height:20%", "height:80px")
            .Replace("height:30%", "height:120px").Replace("height:40%", "height:160px");
        var options = TableGeometryOptions();
        options.Mode = HtmlRenderMode.Paged;
        options.PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(200D / 96D), global::OfficeIMO.OfficeLength.Inches(250D / 96D));
        options.HonorCssPageRules = false;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.Equal(pages, rendered.Pages.Count);
        Assert.Equal(80D, TableGeometryShape(rendered, "td#body1").Height, 3);
        Assert.Equal(120D, TableGeometryShape(rendered, "td#body2").Height, 3);
        Assert.Equal(160D, TableGeometryShape(rendered, "td#body3").Height, 3);
        Assert.Equal(followingY, TableGeometryShape(rendered, "div#next").Y, 3);
        Assert.All(rendered.Pages.Take(2), page => Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Text == "Header"));
        Assert.All(rendered.Pages.Take(2), page => Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Text == "Footer"));
        Assert.Equal(2, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "Header"));
        Assert.Equal(2, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "Footer"));
        foreach (string text in new[] { "Body1", "Body2", "Body3", "Next" }) {
            Assert.Single(rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>(), item => item.Text == text);
        }
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_FinalRepeatedFooterLeavesRoomForFollowingContentWithoutAHeader() {
        string html = TableGeometrySource("<table style='height:380px;width:180px;margin:0;border-spacing:0'><tbody>"
            + "<tr style='height:80px'><td style='padding:0'>Body1</td></tr>"
            + "<tr style='height:120px'><td style='padding:0'>Body2</td></tr>"
            + "<tr style='height:160px'><td style='padding:0'>Body3</td></tr></tbody>"
            + "<tfoot><tr style='height:20px'><td style='padding:0'>Footer</td></tr></tfoot></table>"
            + "<div id='next' style='height:20px;background:red'>Next</div>");
        var options = TableGeometryOptions();
        options.Mode = HtmlRenderMode.Paged;
        options.PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(200D / 96D), global::OfficeIMO.OfficeLength.Inches(250D / 96D));
        options.HonorCssPageRules = false;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Equal(180D, TableGeometryShape(rendered, "div#next").Y, 3);
        Assert.All(rendered.Pages, page => Assert.Single(page.Visuals.OfType<HtmlRenderText>(), text => text.Text == "Footer"));
        foreach (string text in new[] { "Body1", "Body2", "Body3", "Next" }) {
            Assert.Single(rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>(), item => item.Text == text);
        }
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    [InlineData("break-before:page", 200D, 3)]
    [InlineData("page:next", 300D, 3)]
    [InlineData("page:same", 200D, 3)]
    [InlineData("break-before:right", 200D, 3)]
    [InlineData("break-before:left", 200D, 4)]
    public void HtmlTablePercentageHeights_FinalRepeatedFooterHonorsFollowingPageBoundaries(
        string followingStyle, double followingPageWidth, int expectedPages) {
        string html = FinalRepeatedFooterBoundarySource(
            "<div id='next' style='height:20px;background:red;" + followingStyle + "'>Next</div>");
        var options = TableGeometryOptions();
        options.Mode = HtmlRenderMode.Paged;
        options.HonorCssPageRules = true;
        options.MaxPages = expectedPages;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.Equal(expectedPages, rendered.Pages.Count);
        Assert.Equal(followingPageWidth, rendered.Pages[expectedPages - 1].Width, 3);
        Assert.Equal(0D, TableGeometryShape(rendered, "div#next").Y, 3);
        Assert.Single(rendered.Pages[expectedPages - 1].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Next");
        Assert.Equal(2, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "Header"));
        Assert.Equal(2, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "Footer"));
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Fact]
    public void HtmlTablePercentageHeights_FinalFooterRetainsDistinctEmptySuccessorBoundaries() {
        string html = FinalRepeatedFooterBoundarySource(
            "<div style='break-before:page;break-after:page'></div><div id='next'>Next</div>");
        var options = TableGeometryOptions();
        options.Mode = HtmlRenderMode.Paged;
        options.HonorCssPageRules = true;
        options.MaxPages = 4;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.Equal(4, rendered.Pages.Count);
        Assert.Empty(rendered.Pages[2].Visuals.OfType<HtmlRenderText>());
        Assert.Single(rendered.Pages[3].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Next");
        Assert.Equal(2, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "Header"));
        Assert.Equal(2, rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Count(text => text.Text == "Footer"));
        foreach (string text in new[] { "Body1", "Body2", "Body3", "Next" })
            Assert.Single(rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>(), item => item.Text == text);
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    private static string FinalRepeatedFooterBoundarySource(string following) =>
        TableGeometrySource("<style>@page{size:200px 250px;margin:0}"
            + "@page next{size:300px 250px;margin:0}@page same{size:200px 250px;margin:0}</style>"
            + "<table style='height:400px;width:180px;margin:0;border-spacing:0'>"
            + "<thead><tr style='height:20px'><th style='padding:0'>Header</th></tr></thead><tbody>"
            + "<tr style='height:80px'><td style='padding:0'>Body1</td></tr>"
            + "<tr style='height:120px'><td style='padding:0'>Body2</td></tr>"
            + "<tr style='height:160px'><td style='padding:0'>Body3</td></tr></tbody>"
            + "<tfoot><tr style='height:20px'><td style='padding:0'>Footer</td></tr></tfoot></table>" + following);

    [Fact]
    public void HtmlTablePercentageHeights_FollowingInlineContentAndRunningStringStayOnTheFinalFooterPage() {
        string html = TableGeometrySource("<style>@page{size:200px 270px;margin:0 0 20px;@bottom-center{content:string(chapter,last)}}</style>"
            + "<table style='height:400px;width:180px;margin:0;border-spacing:0'>"
            + "<thead><tr style='height:20px'><th style='padding:0'>Header</th></tr></thead><tbody>"
            + "<tr style='height:80px'><td style='padding:0'>Body1</td></tr>"
            + "<tr style='height:120px'><td style='padding:0'>Body2</td></tr>"
            + "<tr style='height:160px'><td style='padding:0'>Body3</td></tr></tbody>"
            + "<tfoot><tr style='height:20px'><td style='padding:0'>Footer</td></tr></tfoot></table>"
            + "<div id='next' style='string-set:chapter content();margin:0'>Next <span>inline</span> continuation</div>");
        var options = TableGeometryOptions();
        options.Mode = HtmlRenderMode.Paged;
        options.HonorCssPageRules = true;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.Equal(2, rendered.Pages.Count);
        HtmlRenderText[] following = rendered.Pages[1].Visuals.OfType<HtmlRenderText>()
            .Where(text => text.SemanticRole != "page-margin" && text.Y >= 200D).ToArray();
        Assert.Equal("Next inline continuation", string.Concat(following.Select(text => text.Text)));
        Assert.All(following, text => Assert.InRange(text.Y, 200D, 249D));
        Assert.Contains(rendered.Pages[1].Visuals.OfType<HtmlRenderText>(), text => text.SemanticRole == "page-margin" && text.Text == "Next inline continuation");
        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.SemanticRole == "page-margin" && text.Text == "Next inline continuation");
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }

    [Theory]
    // Expected offsets and heights were measured in a browser with the same markup.
    [InlineData("<table><tbody style='height:25%'><tr><td id=a>A<tr><td id=b>B<tbody><tr><td id=c>C</table>", "a 0 25;b 25 25;c 50 150")]
    [InlineData("<table><tbody style='height:50%'><tr><td id=a>A<br>A<tr><td id=b>B<tbody><tr><td id=c>C<tr><td id=d>D</table>", "a 0 66.667;b 66.667 33.333;c 100 50;d 150 50")]
    [InlineData("<table><tbody style='height:80%'><tr><td id=a>A<tbody style='height:60%'><tr><td id=b>B<tr><td id=c>C</table>", "a 0 109.091;b 109.091 45.4545;c 154.5455 45.4545")]
    [InlineData("<table><tbody style='height:80%'><tr style='height:50px'><td id=a>A<tbody><tr><td id=c>C</table>", "a 0 160;c 160 40")]
    [InlineData("<table style='height:auto'><tbody style='height:120px'><tr><td id=a>A<br>A<tr><td id=b>B<tbody><tr><td id=c>C</table>", "a 0 80;b 80 40;c 120 20")]
    [InlineData("<table><thead style='height:50px'><tr><td id=h>H<tbody><tr><td id=a>A<tfoot><tr><td id=f>F</table>", "h 0 50;a 50 130;f 180 20")]
    [InlineData("<table><tr><td id=a>A<br>A<br>A<tr><td id=b>B</table>", "a 0 150;b 150 50")]
    [InlineData("<table><tr style='height:40px'><td id=a>A<tr><td id=b>B<tr><td id=c>C</table>", "a 0 40;b 40 80;c 120 80")]
    [InlineData("<table><tr><td id=a style='height:75%'>A<tr><td id=b style='height:75%'>B</table>", "a 0 150;b 150 50")]
    [InlineData("<table><tr><td id=s rowspan=2 style='height:50%'>S<td id=a>A<tr><td id=b>B<tr><td id=c colspan=2>C</table>", "s 0 133.333;a 0 66.667;b 66.667 66.667;c 133.333 66.667")]
    [InlineData("<table style='height:auto'><tr><td id=s rowspan=2>S<br>S<br>S<br>S<br>S<br>S<br>S<td id=a>A<tr><td id=b>B<br>B<br>B</table>", "s 0 140;a 0 35;b 35 105")]
    [InlineData("<table style='height:auto'><tr><td id=s rowspan=3>S<br>S<br>S<br>S<br>S<br>S<br>S<td id=a>A<tr style='height:30px'><td id=b>B<tr><td id=c>C</table>", "s 0 140;a 0 55;b 55 30;c 85 55")]
    public void HtmlTableHeights_GroupsRowsAndSpanningCellsShareHeightAsInBrowsers(string table, string expected) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource(
            "<style>table{height:200px;width:240px;margin:0;border-spacing:0}td{padding:0}</style>" + table), TableGeometryOptions());
        HtmlRenderSemanticGroup[] cells = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderSemanticGroup>().ToArray();

        foreach (string[] item in expected.Split(';').Select(item => item.Split(' '))) {
            HtmlRenderSemanticGroup cell = Assert.Single(cells, group => group.Source == "td#" + item[0]);
            Assert.Equal(double.Parse(item[1], System.Globalization.CultureInfo.InvariantCulture), cell.Y, 2);
            Assert.Equal(double.Parse(item[2], System.Globalization.CultureInfo.InvariantCulture), cell.Height, 2);
        }
        HtmlRenderTestDriver.AssertOnlyUnselectedFontEstimates(rendered);
    }
}
