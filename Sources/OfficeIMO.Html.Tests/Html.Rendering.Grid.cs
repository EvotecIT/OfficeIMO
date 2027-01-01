using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Tests.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlGrid_AutoTrackWrapsLongTextWithinDefiniteContainer() {
        const string html = """
            <div style="display:grid;width:280px;grid-template-columns:auto;grid-template-areas:'body'">
              <main style="display:contents">
                <section style="grid-area:body;background:#eeeeee">
                  <p>Grid layout introduces a two-dimensional system. This paragraph contains enough ordinary words to wrap across several lines inside the available page width.</p>
                </section>
              </main>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 300D);
        HtmlRenderText[] lines = rendered.Pages[0].Visuals.OfType<HtmlRenderText>()
            .Where(text => text.Text.Contains("Grid", StringComparison.Ordinal)
                || text.Text.Contains("ordinary", StringComparison.Ordinal))
            .ToArray();

        Assert.NotEmpty(lines);
        Assert.All(lines, line => Assert.True(line.X + line.Width <= 300D,
            $"Text extends past the 300px canvas: {line.X + line.Width} ({line.Text})."));
    }

    [Fact]
    public void HtmlGrid_AutoTrackHonorsAutomaticItemMinimumBeforeStretching() {
        const string html = """
            <div style="display:grid;width:240px;grid-template-columns:auto 1fr;column-gap:10px">
              <span id="intrinsic-label" style="white-space:nowrap;background:#ff0000">Intrinsic label width</span>
              <span id="flexible-cell" style="background:#0000ff">B</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 260D);
        HtmlRenderShape label = FindGridShape(rendered, "span#intrinsic-label");
        HtmlRenderShape flexible = FindGridShape(rendered, "span#flexible-cell");

        Assert.True(label.Width > 100D);
        Assert.Equal(label.X + label.Width + 10D, flexible.X, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ResolvesIntrinsicTrackKeywordsAndFitContentLimits() {
        const string html = """
            <div style="display:grid;width:360px;grid-template-columns:min-content max-content fit-content(70px);justify-content:start">
              <span id="min-content" style="background:#ff0000">alpha longestword omega</span>
              <span id="max-content" style="background:#00ff00">short words together</span>
              <span id="fit-content" style="background:#0000ff">content that exceeds the authored fit limit</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 380D);
        HtmlRenderShape minimum = FindGridShape(rendered, "span#min-content");
        HtmlRenderShape maximum = FindGridShape(rendered, "span#max-content");
        HtmlRenderShape fitted = FindGridShape(rendered, "span#fit-content");

        Assert.True(minimum.Width < maximum.Width);
        Assert.Equal(minimum.X + minimum.Width, maximum.X, 3);
        Assert.Equal(maximum.X + maximum.Width, fitted.X, 3);
        Assert.True(fitted.Width <= 70D);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_UsesIntrinsicMinmaxFloorBeforeDistributingFractions() {
        const string html = """
            <div style="display:grid;width:240px;grid-template-columns:minmax(min-content,1fr) 1fr">
              <span id="intrinsic-floor" style="white-space:nowrap;background:#ff0000">unbreakable intrinsic floor</span>
              <span id="remaining-fraction" style="background:#0000ff">B</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 260D);
        HtmlRenderShape floor = FindGridShape(rendered, "span#intrinsic-floor");
        HtmlRenderShape remaining = FindGridShape(rendered, "span#remaining-fraction");

        Assert.True(floor.Width > remaining.Width);
        Assert.Equal(floor.X + floor.Width, remaining.X, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ColumnSubgridInheritsResolvedParentTracksAndGap() {
        const string html = """
            <div style="display:grid;width:210px;grid-template-columns:60px 140px;column-gap:10px">
              <div style="display:grid;grid-column:1 / span 2;grid-template-columns:subgrid">
                <span id="subgrid-a" style="background:#ff0000">A</span>
                <span id="subgrid-b" style="background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 230D);
        HtmlRenderShape first = FindGridShape(rendered, "span#subgrid-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#subgrid-b");

        Assert.Equal(60D, first.Width, 3);
        Assert.Equal(70D, second.X, 3);
        Assert.Equal(140D, second.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_RowSubgridInheritsResolvedParentTracksGapAndLineNames() {
        const string html = """
            <div style="display:grid;width:100px;grid-template-columns:100px;grid-template-rows:[top] 30px [middle] 50px [bottom];row-gap:10px">
              <div style="display:grid;grid-row:top / bottom;grid-template-rows:subgrid">
                <span id="row-subgrid-a" style="grid-row:top / middle;background:#ff0000">A</span>
                <span id="row-subgrid-b" style="grid-row:middle / bottom;background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 120D);
        HtmlRenderShape first = FindGridShape(rendered, "span#row-subgrid-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#row-subgrid-b");

        Assert.Equal(0D, first.Y, 3);
        Assert.Equal(30D, first.Height, 3);
        Assert.Equal(40D, second.Y, 3);
        Assert.Equal(50D, second.Height, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_AutoHeightRowSubgridIncludesInheritedParentGap() {
        const string html = """
            <div style="display:grid;width:100px;grid-template-rows:32px 32px;row-gap:8px">
              <div style="display:grid;grid-row:1 / span 2;grid-template-rows:subgrid;align-self:start">
                <span id="auto-row-subgrid-a" style="background:#ff0000">A</span>
                <span id="auto-row-subgrid-b" style="background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 120D);
        HtmlRenderShape first = FindGridShape(rendered, "span#auto-row-subgrid-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#auto-row-subgrid-b");

        Assert.Equal(0D, first.Y, 3);
        Assert.Equal(32D, first.Height, 3);
        Assert.Equal(40D, second.Y, 3);
        Assert.Equal(32D, second.Height, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_AutoHeightRowSubgridKeepsInsetsInsideInheritedExtent() {
        const string html = """
            <div style="display:grid;width:100px;grid-template-rows:32px 32px;row-gap:8px">
              <div style="display:grid;grid-row:1 / span 2;grid-template-rows:subgrid;align-self:start;padding-top:4px;padding-bottom:4px">
                <span id="inset-auto-row-subgrid-a" style="background:#ff0000">A</span>
                <span id="inset-auto-row-subgrid-b" style="background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 120D);
        HtmlRenderShape first = FindGridShape(rendered, "span#inset-auto-row-subgrid-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#inset-auto-row-subgrid-b");

        Assert.Equal(4D, first.Y, 3);
        Assert.Equal(28D, first.Height, 3);
        Assert.Equal(40D, second.Y, 3);
        Assert.Equal(28D, second.Height, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_RowSubgridClampsAutoPlacementToInheritedTracks() {
        const string html = """
            <div style="display:grid;width:100px;grid-template-rows:30px 40px;row-gap:10px">
              <div style="display:grid;grid-row:1 / span 2;grid-template-rows:subgrid">
                <span id="clamped-row-a" style="background:#ff0000">A</span>
                <span id="clamped-row-b" style="background:#00ff00">B</span>
                <span id="clamped-row-c" style="background:#0000ff">C</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 120D);
        HtmlRenderShape first = FindGridShape(rendered, "span#clamped-row-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#clamped-row-b");
        HtmlRenderShape third = FindGridShape(rendered, "span#clamped-row-c");

        Assert.Equal(0D, first.Y, 3);
        Assert.Equal(40D, second.Y, 3);
        Assert.Equal(second.Y, third.Y, 3);
        Assert.Equal(second.Height, third.Height, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ColumnSubgridClampsAutoPlacementToInheritedTracks() {
        const string html = """
            <div style="display:grid;width:90px;grid-template-columns:30px 40px;column-gap:10px">
              <div style="display:grid;grid-column:1 / span 2;grid-template-columns:subgrid;grid-auto-flow:column">
                <span id="clamped-column-a" style="background:#ff0000">A</span>
                <span id="clamped-column-b" style="background:#00ff00">B</span>
                <span id="clamped-column-c" style="background:#0000ff">C</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 120D);
        HtmlRenderShape first = FindGridShape(rendered, "span#clamped-column-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#clamped-column-b");
        HtmlRenderShape third = FindGridShape(rendered, "span#clamped-column-c");

        Assert.Equal(0D, first.X, 3);
        Assert.Equal(40D, second.X, 3);
        Assert.Equal(second.X, third.X, 3);
        Assert.Equal(second.Width, third.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_RowSubgridCentersAuthoredGapAndInsetsOnInheritedLines() {
        const string html = """
            <div style="display:grid;width:100px;grid-template-rows:40px 60px;row-gap:10px">
              <div style="display:grid;grid-row:1 / span 2;grid-template-rows:subgrid;row-gap:20px;padding-top:4px;padding-bottom:6px;border-top:2px solid black;border-bottom:3px solid black">
                <span id="inset-row-a" style="background:#ff0000">A</span>
                <span id="inset-row-b" style="background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 120D);
        HtmlRenderShape first = FindGridShape(rendered, "span#inset-row-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#inset-row-b");

        Assert.Equal(6D, first.Y, 3);
        Assert.Equal(29D, first.Height, 3);
        Assert.Equal(55D, second.Y, 3);
        Assert.Equal(46D, second.Height, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_PlacesDefiniteRowAutomaticColumnBeforeFullyAutomaticSiblings() {
        const string html = """
            <style>.cell{padding:7px;background:#eeeeee;border:1px solid #999}.badge{padding:7px;background:#00ff00}</style>
            <div style="display:grid;width:729px;grid-template-columns:1fr 1fr;grid-template-rows:34px 52px;gap:8px">
              <div style="display:grid;grid-row:1/3;grid-template-rows:subgrid;row-gap:inherit">
                <div id="row-auto-a" class="cell">Inherited row A</div>
                <div id="row-auto-b" class="cell">Inherited row B</div>
              </div>
              <div id="automatic-a" class="badge">Clipped vector badge</div>
              <div id="automatic-b" class="cell">Named page evidence</div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 230D);
        HtmlRenderShape first = FindGridShape(rendered, "div#row-auto-a");
        HtmlRenderShape second = FindGridShape(rendered, "div#row-auto-b");
        HtmlRenderShape automaticFirst = FindGridShape(rendered, "div#automatic-a");
        HtmlRenderShape automaticSecond = FindGridShape(rendered, "div#automatic-b");

        Assert.Equal(0D, first.X, 3);
        Assert.Equal(0D, second.X, 3);
        Assert.True(automaticFirst.X > first.X);
        Assert.Equal(automaticFirst.X, automaticSecond.X, 3);
        Assert.Equal(0D, automaticFirst.Y, 3);
        Assert.True(automaticSecond.Y > automaticFirst.Y);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_RowFlowKeepsDefiniteColumnItemsInDocumentOrder() {
        const string html = """
            <div style="display:grid;width:320px;grid-template-columns:80px 110px 110px;grid-template-rows:60px 60px;gap:10px">
              <div style="display:grid;grid-column:1 / 4;grid-row:1 / 3;grid-template-columns:subgrid;grid-template-rows:subgrid">
                <span id="owner" style="grid-row:1 / 3;background:#111111">Owner</span>
                <span id="status" style="background:#222222">Status</span>
                <span id="evidence" style="background:#333333">Evidence</span>
                <span id="summary" style="grid-column:2 / 4;background:#444444">Summary</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 340D);
        HtmlRenderShape owner = FindGridShape(rendered, "span#owner");
        HtmlRenderShape status = FindGridShape(rendered, "span#status");
        HtmlRenderShape evidence = FindGridShape(rendered, "span#evidence");
        HtmlRenderShape summary = FindGridShape(rendered, "span#summary");

        Assert.Equal(0D, owner.X, 3);
        Assert.Equal(90D, status.X, 3);
        Assert.Equal(210D, evidence.X, 3);
        Assert.Equal(90D, summary.X, 3);
        Assert.Equal(status.Y, evidence.Y, 3);
        Assert.True(summary.Y > status.Y);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_RowAndColumnSubgridPreservesAuthoredOperationsBoardPlacement() {
        const string html = """
            <style>
            *{box-sizing:border-box}.board{display:grid;grid-template-columns:130px 1fr 1fr;grid-template-rows:auto 72px 72px;gap:10px;width:672px}
            .team{display:grid;grid-column:1/4;grid-template-columns:subgrid;grid-template-rows:subgrid;grid-row:2/4}
            .team>*{padding:12px;border:1px solid #b7c7dc}.label{grid-row:1/3;background:#183b66}.metric{background:#edf5ff}.wide{grid-column:2/4}
            </style>
            <section class="board"><strong>Team</strong><strong>Status</strong><strong>Evidence</strong><div class="team">
              <div id="owner" class="label">Document platform</div>
              <div id="status" class="metric">Ready</div>
              <div id="evidence" class="metric">42 verified artifacts</div>
              <div id="summary" class="metric wide">Reference</div>
            </div></section>
            """;

        var parsed = HtmlDocumentParser.ParseDocument(html);
        HtmlComputedStyle ownerStyle = HtmlComputedStyleEngine.Compute(parsed)[parsed.QuerySelector("#owner")!];
        Assert.Equal(new[] { "1", "3" }, ownerStyle.GetValue("grid-row").Split('/').Select(value => value.Trim()));
        Assert.True(ownerStyle.IsSpecifiedValue("grid-row"));
        HtmlRenderDocument rendered = RenderGrid(html, 672D);
        HtmlRenderShape owner = FindGridShape(rendered, "div#owner");
        HtmlRenderShape status = FindGridShape(rendered, "div#status");
        HtmlRenderShape evidence = FindGridShape(rendered, "div#evidence");
        HtmlRenderShape summary = FindGridShape(rendered, "div#summary");

        Assert.Equal(0D, owner.X, 3);
        Assert.Equal(140D, status.X, 3);
        Assert.True(evidence.X > status.X);
        Assert.Equal(status.Y, evidence.Y, 3);
        Assert.Equal(140D, summary.X, 3);
        Assert.True(summary.Y > status.Y);
    }

    [Fact]
    public void HtmlGrid_ColumnSubgridFitsInheritedTracksInsideItsEdgeInsets() {
        const string html = """
            <div style="display:grid;width:210px;grid-template-columns:60px 140px;column-gap:10px">
              <div style="display:grid;grid-column:1 / span 2;grid-template-columns:subgrid;padding-left:10px;padding-right:20px;border-left:2px solid black;border-right:3px solid black">
                <span id="inset-subgrid-a" style="background:#ff0000">A</span>
                <span id="inset-subgrid-b" style="background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 230D);
        HtmlRenderShape first = FindGridShape(rendered, "span#inset-subgrid-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#inset-subgrid-b");

        Assert.Equal(12D, first.X, 3);
        Assert.Equal(48D, first.Width, 3);
        Assert.Equal(70D, second.X, 3);
        Assert.Equal(117D, second.Width, 3);
        Assert.Equal(187D, second.X + second.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ColumnSubgridCentersDifferentGapsOnInheritedGridLines() {
        const string html = """
            <div style="display:grid;width:210px;grid-template-columns:60px 140px;column-gap:10px">
              <div style="display:grid;grid-column:1 / span 2;grid-template-columns:subgrid;column-gap:0">
                <span id="zero-gap-a" style="background:#ff0000">A</span>
                <span id="zero-gap-b" style="background:#0000ff">B</span>
              </div>
              <div style="display:grid;grid-column:1 / span 2;grid-template-columns:subgrid;column-gap:20px">
                <span id="wide-gap-a" style="background:#ff0000">A</span>
                <span id="wide-gap-b" style="background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 230D);
        HtmlRenderShape zeroFirst = FindGridShape(rendered, "span#zero-gap-a");
        HtmlRenderShape zeroSecond = FindGridShape(rendered, "span#zero-gap-b");
        HtmlRenderShape wideFirst = FindGridShape(rendered, "span#wide-gap-a");
        HtmlRenderShape wideSecond = FindGridShape(rendered, "span#wide-gap-b");

        Assert.Equal(65D, zeroFirst.Width, 3);
        Assert.Equal(65D, zeroSecond.X, 3);
        Assert.Equal(145D, zeroSecond.Width, 3);
        Assert.Equal(55D, wideFirst.Width, 3);
        Assert.Equal(75D, wideSecond.X, 3);
        Assert.Equal(135D, wideSecond.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_MinmaxAutoPreservesTheAutomaticItemMinimum() {
        const string html = "<div style='display:grid;width:200px;grid-template-columns:minmax(auto,1fr) minmax(0,1fr)'>"
            + "<span id='automatic-floor' style='white-space:nowrap;background:red'>unbreakable-automatic-minimum</span>"
            + "<span id='remaining-fraction' style='background:blue'>B</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 220D);
        HtmlRenderShape floor = FindGridShape(rendered, "span#automatic-floor");
        HtmlRenderShape remaining = FindGridShape(rendered, "span#remaining-fraction");

        Assert.True(floor.Width > remaining.Width);
        Assert.Equal(floor.X + floor.Width, remaining.X, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_FitContentLimitDoesNotShrinkBelowMinContent() {
        const string html = """
            <div style="display:grid;width:260px;grid-template-columns:fit-content(10px) 20px;justify-content:start">
              <span id="fit-floor" style="white-space:nowrap;background:#ff0000">unbreakable-intrinsic-floor</span>
              <span id="fit-sibling" style="background:#0000ff">B</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 280D);
        HtmlRenderShape fitted = FindGridShape(rendered, "span#fit-floor");
        HtmlRenderShape sibling = FindGridShape(rendered, "span#fit-sibling");

        Assert.True(fitted.Width > 10D);
        Assert.Equal(fitted.X + fitted.Width, sibling.X, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_RedistributesSpanningMaxContentAfterFitContentCaps() {
        const string html = "<div style='display:grid;width:260px;grid-template-columns:fit-content(10px) max-content;justify-content:start'>"
            + "<span id='spanning' style='grid-column:1 / span 2;white-space:nowrap;background:green'>long spanning intrinsic contribution</span>"
            + "<span id='capped' style='grid-column:1;background:red'>A</span>"
            + "<span id='growing' style='grid-column:2;background:blue'>B</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 280D);
        HtmlRenderShape capped = FindGridShape(rendered, "span#capped");
        HtmlRenderShape growing = FindGridShape(rendered, "span#growing");
        HtmlRenderShape spanning = FindGridShape(rendered, "span#spanning");

        Assert.True(capped.Width <= 20D, $"Expected capped track near fit-content limit, got {capped.Width:F2}; growing={growing.Width:F2}; spanning={spanning.Width:F2}.");
        Assert.True(growing.Width > capped.Width * 5D, $"Expected remaining deficit in uncapped track, got capped={capped.Width:F2}; growing={growing.Width:F2}; spanning={spanning.Width:F2}.");
        Assert.Equal(capped.Width + growing.Width, spanning.Width, 3);
    }

    [Fact]
    public void HtmlGrid_ColumnSubgridAcceptsAdditionalLineNames() {
        const string html = """
            <div style="display:grid;width:210px;grid-template-columns:60px 140px;column-gap:10px">
              <div style="display:grid;grid-column:1 / span 2;grid-template-columns:subgrid [start] [end]">
                <span id="named-subgrid-a" style="background:#ff0000">A</span>
                <span id="named-subgrid-b" style="background:#0000ff">B</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 230D);
        HtmlRenderShape first = FindGridShape(rendered, "span#named-subgrid-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#named-subgrid-b");

        Assert.Equal(60D, first.Width, 3);
        Assert.Equal(70D, second.X, 3);
        Assert.Equal(140D, second.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ColumnSubgridAssignsAdjacentLineNameSetsToDistinctInheritedLines() {
        const string html = """
            <div style="display:grid;width:210px;grid-template-columns:60px 140px;column-gap:10px">
              <div style="display:grid;grid-column:1 / span 2;grid-template-columns:subgrid [left] [middle] [right]">
                <span id="named-subgrid" style="grid-column:left / middle;background:#ff0000">A</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 230D);
        HtmlRenderShape item = FindGridShape(rendered, "span#named-subgrid");

        Assert.Equal(0D, item.X, 3);
        Assert.Equal(60D, item.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ColumnSubgridCarriesParentLineNamesIntoItsLocalSpan() {
        const string html = """
            <div style="display:grid;width:260px;grid-template-columns:[outer] 40px [left] 60px [middle] 140px [right];column-gap:10px">
              <div style="display:grid;grid-column:left / right;grid-template-columns:subgrid">
                <span id="inherited-subgrid" style="grid-column:middle / right;background:#ff0000">A</span>
              </div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 280D);
        HtmlRenderShape item = FindGridShape(rendered, "span#inherited-subgrid");

        Assert.Equal(120D, item.X, 3);
        Assert.Equal(140D, item.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Theory]
    [InlineData("alpha-beta")]
    [InlineData("alpha\u200Bbeta")]
    [InlineData("漢字仮名")]
    public void HtmlGrid_MinContentUsesSharedUnicodeAndPunctuationBreaks(string content) {
        string html = "<div style='display:grid;width:260px;grid-template-columns:min-content max-content;justify-content:start'>"
            + "<span id='minimum' style='background:red'>" + content + "</span>"
            + "<span id='maximum' style='background:blue'>" + content + "</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 280D);
        HtmlRenderShape minimum = FindGridShape(rendered, "span#minimum");
        HtmlRenderShape maximum = FindGridShape(rendered, "span#maximum");

        Assert.True(minimum.Width < maximum.Width, content);
    }

    [Fact]
    public void HtmlGrid_MinContentKeepsUnspacedSolidusTokenTogether() {
        const string html = "<div style='display:grid;width:260px;grid-template-columns:min-content max-content;justify-content:start'>"
            + "<span id='minimum' style='background:red'>alpha/beta</span>"
            + "<span id='maximum' style='background:blue'>alpha/beta</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 280D);
        HtmlRenderShape minimum = FindGridShape(rendered, "span#minimum");
        HtmlRenderShape maximum = FindGridShape(rendered, "span#maximum");

        Assert.Equal(maximum.Width, minimum.Width, 3);
    }

    [Fact]
    public void HtmlGrid_MaxContentTrackIncludesReplacedContentInsideAWrapper() {
        const string pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=";
        string html = "<div style='display:grid;width:300px;grid-template-columns:max-content 1fr'>"
            + "<div id='wrapper' style='background:red'><img src='data:image/png;base64," + pixel + "' style='width:200px;height:10px'></div>"
            + "<span id='after' style='background:blue'>B</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 320D);
        HtmlRenderShape wrapper = FindGridShape(rendered, "div#wrapper");
        HtmlRenderShape after = FindGridShape(rendered, "span#after");

        Assert.Equal(200D, wrapper.Width, 3);
        Assert.Equal(wrapper.X + wrapper.Width, after.X, 3);
    }

    [Fact]
    public void HtmlGrid_PercentageMaximumDoesNotCapIntrinsicImageTrack() {
        string image = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(500, 100));
        string html = "<div style='display:grid;width:200px;grid-template-columns:max-content 1fr'>"
            + "<img src='data:image/png;base64," + image + "' style='width:100%;max-width:100%'>"
            + "<span id='after' style='background:blue'>B</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 200D);
        HtmlRenderShape after = FindGridShape(rendered, "span#after");
        Assert.Equal(500D, after.X, 1);
    }

    [Fact]
    public void HtmlGrid_MaxContentSumsAdjacentInlineReplacedElementsAndText() {
        const string pixel = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=";
        string html = "<div style='display:grid;width:300px;grid-template-columns:max-content 1fr'>"
            + "<div id='wrapper' style='background:red'><img src='data:image/png;base64," + pixel + "' style='width:80px;height:10px'>"
            + "<img src='data:image/png;base64," + pixel + "' style='width:60px;height:10px'><span style='font-size:10px'>XX</span></div>"
            + "<span id='after' style='background:blue'>B</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 320D);
        HtmlRenderShape wrapper = FindGridShape(rendered, "div#wrapper");
        HtmlRenderShape after = FindGridShape(rendered, "span#after");

        Assert.True(wrapper.Width > 150D);
        Assert.Equal(wrapper.X + wrapper.Width, after.X, 3);
    }

    [Fact]
    public void HtmlGrid_IntrinsicTracksIgnoreHiddenAndOutOfFlowDescendantText() {
        const string html = """
            <div style="display:grid;width:240px;grid-template-columns:max-content 20px;justify-content:start">
              <div id="wrapper" style="background:red">A<span style="display:none">hidden-unbreakable-intrinsic-content</span><span style="position:absolute">positioned-unbreakable-intrinsic-content</span></div>
              <span id="after" style="background:blue">B</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 260D);
        HtmlRenderShape wrapper = FindGridShape(rendered, "div#wrapper");
        HtmlRenderShape after = FindGridShape(rendered, "span#after");

        Assert.InRange(wrapper.Width, 1D, 30D);
        Assert.Equal(wrapper.X + wrapper.Width, after.X, 3);
    }

    [Fact]
    public void HtmlGrid_IntrinsicTracksMeasureRenderableTextWithDescendantStyles() {
        const string html = """
            <div style="display:grid;width:400px;grid-template-columns:max-content 20px;justify-content:start">
              <div id="wrapper" style="background:red"><span style="font-size:80px">WWW</span></div>
              <span id="after" style="background:blue">B</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 420D);
        HtmlRenderShape wrapper = FindGridShape(rendered, "div#wrapper");
        HtmlRenderShape after = FindGridShape(rendered, "span#after");

        Assert.True(wrapper.Width > 150D);
        Assert.Equal(wrapper.X + wrapper.Width, after.X, 3);
    }

    [Fact]
    public void HtmlGrid_MaxContentUsesTheWidestBlockLineInsteadOfConcatenatingBlocks() {
        const string html = """
            <div style="display:grid;width:400px;grid-template-columns:max-content max-content;justify-content:start">
              <div id="wrapper" style="background:red"><div>WWWW</div><div>iiii</div></div>
              <span id="reference" style="background:blue">WWWW</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 420D);
        HtmlRenderShape wrapper = FindGridShape(rendered, "div#wrapper");
        HtmlRenderShape reference = FindGridShape(rendered, "span#reference");

        Assert.Equal(reference.Width, wrapper.Width, 3);
        Assert.Equal(wrapper.X + wrapper.Width, reference.X, 3);
    }

    [Fact]
    public void HtmlGrid_MaxContentPreservesAuthoredWhitespaceWhenTheDescendantStyleRequiresIt() {
        const string html = """
            <div style="display:grid;width:400px;grid-template-columns:max-content max-content;justify-content:start">
              <span id="preserved" style="white-space:pre;background:red">A     B</span>
              <span id="collapsed" style="background:blue">A     B</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 420D);
        HtmlRenderShape preserved = FindGridShape(rendered, "span#preserved");
        HtmlRenderShape collapsed = FindGridShape(rendered, "span#collapsed");

        Assert.True(preserved.Width > collapsed.Width + 20D);
        Assert.Equal(preserved.X + preserved.Width, collapsed.X, 3);
    }

    [Fact]
    public void HtmlGrid_DoesNotLeakSubgridTracksThroughANonGridWrapper() {
        const string html = """
            <div style="display:grid;width:200px;grid-template-columns:60px 140px">
              <div style="grid-column:1 / span 2"><section><div id="nested" style="display:grid;grid-template-columns:subgrid"><span>A</span><span>B</span></div></section></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 220D);

        Assert.Contains(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported
            && diagnostic.Source == "div#nested");
    }

    [Fact]
    public void HtmlGrid_DoesNotLeakRowSubgridTracksThroughANonGridWrapper() {
        const string html = """
            <div style="display:grid;width:200px;grid-template-rows:[top] 40px [middle] 40px [bottom]">
              <div style="grid-row:top / bottom"><section><div id="nested" style="display:grid;grid-template-rows:subgrid"><span>A</span><span>B</span></div></section></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 220D);

        Assert.Contains(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported
            && diagnostic.Source == "div#nested");
        Assert.Throws<HtmlConversionException>(() => HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 220D,
            Margins = HtmlRenderMargins.All(0D),
            LossPolicy = OfficeLossPolicy.Fail
        }));
    }

    [Fact]
    public void HtmlGrid_FractionalColumnGrowsToItsLongestUnbreakableItem() {
        const string html = """
            <div style="display:grid;width:120px;grid-template-columns:1fr 1fr">
              <span id="first" style="background:#ff0000"><i style="display:inline-block;width:80px;height:8px"></i></span>
              <span id="second" style="background:#0000ff"><i style="display:inline-block;width:10px;height:8px"></i></span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 140D);

        Assert.Equal(80D, FindGridShape(rendered, "span#first").Width, 3);
        Assert.Equal(40D, FindGridShape(rendered, "span#second").Width, 3);
        rendered.ThrowIfLoss();
    }

    [Fact]
    public void HtmlGrid_ExplicitZeroFractionMinimumAllowsIntentionalContentOverflowWithoutFallback() {
        const string html = """
            <div style="display:grid;width:120px;grid-template-columns:repeat(2,minmax(0,1fr))">
              <span id="first" style="white-space:nowrap;background:#ff0000">This intrinsic label intentionally overflows</span>
              <span id="second" style="background:#0000ff">Cell</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 140D);
        HtmlRenderShape first = FindGridShape(rendered, "span#first");
        HtmlRenderShape second = FindGridShape(rendered, "span#second");

        Assert.Equal(60D, first.Width, 3);
        Assert.Equal(60D, second.Width, 3);
        Assert.DoesNotContain(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported &&
            diagnostic.Detail != null && diagnostic.Detail.Contains("fractional automatic minimum", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlGrid_ResolvesFixedFractionAndImplicitTracks() {
        const string html = """
            <div style="display:grid;width:300px;grid-template-columns:100px 1fr 2fr;grid-auto-rows:40px;gap:5px 10px">
              <div id="grid-a" style="background:#ff0000"></div>
              <div id="grid-b" style="background:#0000ff"></div>
              <div id="grid-c" style="background:#00ff00"></div>
              <div id="grid-d" style="background:#ffff00"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 320D);
        HtmlRenderShape a = FindGridShape(rendered, "div#grid-a");
        HtmlRenderShape b = FindGridShape(rendered, "div#grid-b");
        HtmlRenderShape c = FindGridShape(rendered, "div#grid-c");
        HtmlRenderShape d = FindGridShape(rendered, "div#grid-d");

        Assert.Equal(0D, a.X, 3);
        Assert.Equal(100D, a.Width, 3);
        Assert.Equal(110D, b.X, 3);
        Assert.Equal(60D, b.Width, 3);
        Assert.Equal(180D, c.X, 3);
        Assert.Equal(120D, c.Width, 3);
        Assert.Equal(0D, d.X, 3);
        Assert.Equal(45D, d.Y, 3);
        Assert.All(new[] { a, b, c, d }, shape => Assert.Equal(40D, shape.Height, 3));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridLayoutPending);
    }

    [Fact]
    public void HtmlGrid_HonorsNumericPlacementAndSpans() {
        const string html = """
            <div style="display:grid;width:300px;grid-template-columns:repeat(3,1fr);grid-auto-rows:auto;gap:5px 10px">
              <div id="placed-a" style="grid-column:2 / span 2;grid-row:1;height:30px;background:#ff0000"></div>
              <div id="placed-b" style="grid-area:2 / 1 / 3 / 3;height:40px;background:#0000ff"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 320D);
        HtmlRenderShape a = FindGridShape(rendered, "div#placed-a");
        HtmlRenderShape b = FindGridShape(rendered, "div#placed-b");

        Assert.Equal(310D / 3D, a.X, 3);
        Assert.Equal(590D / 3D, a.Width, 3);
        Assert.Equal(0D, a.Y, 3);
        Assert.Equal(0D, b.X, 3);
        Assert.Equal(590D / 3D, b.Width, 3);
        Assert.Equal(35D, b.Y, 3);
    }

    [Fact]
    public void HtmlGrid_ResolvesRepeatMinmaxAndDenseAutoPlacement() {
        const string html = """
            <div style="display:grid;width:200px;grid-template-columns:minmax(50px,1fr) 1fr;grid-auto-rows:20px">
              <div id="minmax-equal-a" style="background:#ff0000"></div><div id="minmax-equal-b" style="background:#0000ff"></div>
            </div>
            <div style="display:grid;width:200px;grid-template-columns:minmax(150px,1fr) 1fr;grid-auto-rows:20px">
              <div id="minmax-frozen-a" style="background:#00ff00"></div><div id="minmax-frozen-b" style="background:#ffff00"></div>
            </div>
            <div style="display:grid;width:300px;grid-template-columns:repeat(3,1fr);grid-auto-flow:row dense;grid-auto-rows:20px">
              <div id="dense-a" style="grid-column:span 2;background:#ff0000"></div>
              <div id="dense-b" style="grid-column:span 2;background:#0000ff"></div>
              <div id="dense-c" style="background:#00ff00"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 320D);

        Assert.Equal(100D, FindGridShape(rendered, "div#minmax-equal-a").Width, 3);
        Assert.Equal(100D, FindGridShape(rendered, "div#minmax-equal-b").Width, 3);
        Assert.Equal(150D, FindGridShape(rendered, "div#minmax-frozen-a").Width, 3);
        Assert.Equal(50D, FindGridShape(rendered, "div#minmax-frozen-b").Width, 3);
        HtmlRenderShape denseA = FindGridShape(rendered, "div#dense-a");
        HtmlRenderShape denseB = FindGridShape(rendered, "div#dense-b");
        HtmlRenderShape denseC = FindGridShape(rendered, "div#dense-c");
        Assert.Equal(denseA.Y, denseC.Y, 3);
        Assert.True(denseB.Y > denseA.Y);
        Assert.Equal(200D, denseC.X, 3);
    }

    [Fact]
    public void HtmlGridItems_IncludeAnonymousGeneratedAndDisplayContentsContent() {
        const string html = """
            <style>
              #grid-items::before { content:'Before'; background:#00ff00 }
              #grid-items::after { content:'After' }
            </style>
            <div id="grid-items" style="display:grid;width:240px;grid-template-columns:repeat(2,1fr);grid-auto-rows:30px;gap:5px">
              Direct
              <span style="display:contents"><span id="grid-middle" style="background:#ff0000">Middle</span></span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 260D);
        IReadOnlyList<HtmlRenderText> texts = rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderText>().ToList();

        Assert.Single(texts, text => text.Text == "Before");
        Assert.Single(texts, text => text.Text == "Direct");
        Assert.Single(texts, text => text.Text == "Middle");
        Assert.Single(texts, text => text.Text == "After");
        Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#grid-items::before" && shape.Shape.FillColor.HasValue);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridLayoutPending);
    }

    [Fact]
    public void HtmlGrid_MapsNamedTemplateAreasToRectangularCells() {
        const string html = """
            <div style='display:grid;width:200px;grid-template-areas:"header header" "side main";grid-template-columns:80px 1fr;grid-auto-rows:30px'>
              <div id="area-header" style="grid-area:header;background:#ff0000"></div>
              <div id="area-side" style="grid-area:side;background:#0000ff"></div>
              <div id="area-main" style="grid-area:main;background:#00ff00"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 220D);
        HtmlRenderShape header = FindGridShape(rendered, "div#area-header");
        HtmlRenderShape side = FindGridShape(rendered, "div#area-side");
        HtmlRenderShape main = FindGridShape(rendered, "div#area-main");

        Assert.Equal(0D, header.X, 3);
        Assert.Equal(200D, header.Width, 3);
        Assert.Equal(0D, header.Y, 3);
        Assert.Equal(0D, side.X, 3);
        Assert.Equal(80D, side.Width, 3);
        Assert.Equal(30D, side.Y, 3);
        Assert.Equal(80D, main.X, 3);
        Assert.Equal(120D, main.Width, 3);
        Assert.Equal(30D, main.Y, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ColumnAutoFlowFillsRowsBeforeCreatingImplicitColumns() {
        const string html = """
            <div style="display:grid;width:200px;grid-template-rows:repeat(2,30px);grid-auto-columns:50px;grid-auto-flow:column;gap:5px 10px;justify-content:start">
              <div id="flow-column-a" style="background:#ff0000"></div>
              <div id="flow-column-b" style="background:#0000ff"></div>
              <div id="flow-column-c" style="background:#00ff00"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 220D);

        Assert.Equal(0D, FindGridShape(rendered, "div#flow-column-a").X, 3);
        Assert.Equal(0D, FindGridShape(rendered, "div#flow-column-a").Y, 3);
        Assert.Equal(0D, FindGridShape(rendered, "div#flow-column-b").X, 3);
        Assert.Equal(35D, FindGridShape(rendered, "div#flow-column-b").Y, 3);
        Assert.Equal(60D, FindGridShape(rendered, "div#flow-column-c").X, 3);
        Assert.Equal(0D, FindGridShape(rendered, "div#flow-column-c").Y, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_ResolvesNamedTemplateLines() {
        const string html = """
            <div style="display:grid;width:200px;grid-template-columns:[side-start] 80px [side-end main-start] 1fr [main-end];grid-template-rows:[top] 30px [bottom]">
              <div id="named-side" style="grid-column:side-start / side-end;grid-row:top / bottom;background:#ff0000"></div>
              <div id="named-main" style="grid-column:main-start / main-end;grid-row:top / bottom;background:#0000ff"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 220D);

        Assert.Equal(0D, FindGridShape(rendered, "div#named-side").X, 3);
        Assert.Equal(80D, FindGridShape(rendered, "div#named-side").Width, 3);
        Assert.Equal(80D, FindGridShape(rendered, "div#named-main").X, 3);
        Assert.Equal(120D, FindGridShape(rendered, "div#named-main").Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_DistinguishesResponsiveAutoFitAndAutoFillTracks() {
        const string html = """
            <div style="display:grid;width:450px;grid-template-columns:repeat(auto-fit,minmax(100px,1fr));column-gap:10px;grid-auto-rows:20px">
              <div id="auto-fit-a" style="background:#ff0000"></div><div id="auto-fit-b" style="background:#0000ff"></div>
            </div>
            <div style="display:grid;width:450px;grid-template-columns:repeat(auto-fill,minmax(100px,1fr));column-gap:10px;grid-auto-rows:20px">
              <div id="auto-fill-a" style="background:#00ff00"></div><div id="auto-fill-b" style="background:#ffff00"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 470D);

        Assert.Equal(220D, FindGridShape(rendered, "div#auto-fit-a").Width, 3);
        Assert.Equal(230D, FindGridShape(rendered, "div#auto-fit-b").X, 3);
        Assert.Equal(105D, FindGridShape(rendered, "div#auto-fill-a").Width, 3);
        Assert.Equal(115D, FindGridShape(rendered, "div#auto-fill-b").X, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_AppliesContainerAndItemAlignment() {
        const string html = """
            <div style="display:grid;width:200px;height:100px;grid-template-columns:repeat(2,1fr);grid-template-rows:100px;justify-items:center;align-items:end">
              <div id="aligned-a" style="width:20px;height:30px;background:#ff0000"></div>
              <div id="aligned-b" style="width:20px;height:30px;justify-self:end;align-self:center;background:#0000ff"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 220D);
        HtmlRenderShape a = FindGridShape(rendered, "div#aligned-a");
        HtmlRenderShape b = FindGridShape(rendered, "div#aligned-b");

        Assert.Equal(40D, a.X, 3);
        Assert.Equal(70D, a.Y, 3);
        Assert.Equal(180D, b.X, 3);
        Assert.Equal(35D, b.Y, 3);
    }

    [Theory]
    [InlineData("align-items:baseline", "")]
    [InlineData("align-items:first baseline", "")]
    [InlineData("align-items:start", "align-self:first baseline")]
    [InlineData("place-items:first baseline", "")]
    public void HtmlGrid_AlignsFirstTextBaselinesWithinEachRow(string containerAlignment, string itemAlignment) {
        string html = "<div style='display:grid;width:200px;grid-template-columns:100px 100px;grid-template-rows:50px;" + containerAlignment + "'>"
            + "<span style='font-size:12px;line-height:18px;" + itemAlignment + "'>Small</span>"
            + "<span style='font-size:24px;line-height:30px;" + itemAlignment + "'>Large</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 220D);
        HtmlRenderText small = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Small");
        HtmlRenderText large = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Large");
        double smallBaseline = small.Y + small.Font.Size;
        double largeBaseline = large.Y + large.Font.Size;

        Assert.Equal(largeBaseline, smallBaseline, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Theory]
    [InlineData("manual", "typo&shy;graphy")]
    [InlineData("auto", "typography")]
    public void HtmlGrid_MinContentUsesManualAndAutomaticHyphenation(string hyphens, string content) {
        string html = "<div style='display:grid;width:260px;grid-template-columns:min-content max-content;justify-content:start'>"
            + "<span id='minimum' style='hyphens:" + hyphens + ";background:red'>" + content + "</span>"
            + "<span id='maximum' style='hyphens:" + hyphens + ";background:blue'>" + content + "</span></div>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 280D,
            Margins = HtmlRenderMargins.All(0D),
            TextHyphenationCallback = token => token == "typography" ? new[] { 4 } : Array.Empty<int>()
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        Assert.True(FindGridShape(rendered, "span#minimum").Width < FindGridShape(rendered, "span#maximum").Width, hyphens);
    }

    [Fact]
    public void HtmlGrid_AutoFitCollapsesLeadingAndInteriorEmptyTracksWithoutRenumberingLines() {
        const string html = """
            <div style="display:grid;width:450px;grid-template-columns:repeat(auto-fit,minmax(100px,1fr));column-gap:10px;grid-auto-rows:20px">
              <div id="second" style="grid-column:2;background:#ff0000"></div>
              <div id="fourth" style="grid-column:4;background:#0000ff"></div>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 470D);

        HtmlRenderShape second = FindGridShape(rendered, "div#second");
        HtmlRenderShape fourth = FindGridShape(rendered, "div#fourth");
        Assert.Equal(0D, second.X, 3);
        Assert.Equal(225D, second.Width, 3);
        Assert.Equal(225D, fourth.X, 3);
        Assert.Equal(225D, fourth.Width, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlGrid_AlignsBaselinesWhenTheFirstTextIsInsideAVisualGroup() {
        const string html = """
            <div style="display:grid;width:200px;grid-template-columns:100px 100px;grid-template-rows:60px;align-items:baseline">
              <div><p style="margin:0;font-size:12px;line-height:18px">Nested</p></div>
              <span style="font-size:24px;line-height:30px">Large</span>
            </div>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 220D);
        HtmlRenderVisual[] scene = EnumerateRenderVisuals(rendered.Pages[0].Visuals).ToArray();
        HtmlRenderText nested = Assert.Single(scene.OfType<HtmlRenderText>(), text => text.Text == "Nested");
        HtmlRenderText large = Assert.Single(scene.OfType<HtmlRenderText>(), text => text.Text == "Large");
        double nestedBaseline = nested.Y + nested.Font.Size;
        double largeBaseline = large.Y + large.Font.Size;

        Assert.Equal(largeBaseline, nestedBaseline, 3);
    }

    [Fact]
    public void HtmlGrid_PaginatesOnlyAtUnspannedRowBoundaries() {
        const string html = """
            <div style="height:20px;margin:0">Before</div>
            <div style="display:grid;width:100px;grid-template-columns:1fr;grid-auto-rows:40px">
              <div id="grid-page-one" style="background:#ff0000">One</div>
              <div id="grid-page-two" style="background:#0000ff">Two</div>
            </div>
            """;
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(2D), global::OfficeIMO.OfficeLength.Inches(70D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#grid-page-one");
        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#grid-page-two");
        Assert.Contains(rendered.Pages[1].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "div#grid-page-two");
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment || diagnostic.Code == HtmlRenderDiagnosticCodes.VisualFragmentUnsupported);
    }

    [Fact]
    public void HtmlGrid_PaginatesInsideOneOversizedItemAtNestedBlockBoundaries() {
        const string html = """
            <div id="grid" style="display:grid;grid-template-columns:100px">
              <div id="oversized" style="background:#eeeeee">
                <div style="height:20px">One</div><div style="height:20px">Two</div>
                <div style="height:20px">Three</div><div style="height:20px">Four</div>
                <div style="height:20px">Five</div><div style="height:20px">Six</div>
              </div>
            </div>
            """;
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(2D), global::OfficeIMO.OfficeLength.Inches(50D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        Assert.Equal(3, rendered.Pages.Count);
        Assert.All(rendered.Pages, page => Assert.True(page.Visuals.Count > 1));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ForcedFragment
            || diagnostic.Code == HtmlRenderDiagnosticCodes.VisualFragmentUnsupported);
    }

    [Fact]
    public void HtmlGrid_FlowsThroughPngSvgAndSearchablePdf() {
        const string html = """
            <div style="display:grid;width:50px;grid-template-columns:20px 20px;grid-template-rows:20px;column-gap:10px">
              <div style="background:#ff0000"></div>
              <div style="background:#0000ff"></div>
            </div>
            <p style="margin:0">GridPdfMarker</p>
            """;
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 80D, Margins = HtmlRenderMargins.All(8D) };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        OfficeImageExportResult png = HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Png));
        string svg = Encoding.UTF8.GetString(HtmlConversionDocument.Parse(html).ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        HtmlPdfExportOptions pdfOptions = new HtmlPdfExportOptions();
        string pdfText = string.Concat(PdfCore.PdfReadDocument.Open((OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes()).ExtractText().Where(character => !char.IsWhiteSpace(character)));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(10, 10));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(40, 10));
        Assert.Equal(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }, png.Bytes.Take(8));
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(svg);
        Assert.Equal(OfficeColor.Red, svgRaster.GetPixel(10, 10));
        Assert.Equal(OfficeColor.White, svgRaster.GetPixel(33, 10));
        Assert.Equal(OfficeColor.Blue, svgRaster.GetPixel(40, 10));
        Assert.Contains("GridPdfMarker", pdfText, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlInlineGrid_ParticipatesAsAnAtomicLinkedInlineBox() {
        const string html = """
            <p style="margin:0">Before <a href="https://example.com/grid"><span id="inline-grid" style="display:inline-grid;width:80px;height:20px;grid-template-columns:20px 20px;column-gap:10px">
              <span id="inline-grid-a" style="background:#ff0000"></span>
              <span id="inline-grid-b" style="background:#0000ff"></span>
            </span></a> After</p>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 240D);
        HtmlRenderShape a = FindGridShape(rendered, "span#inline-grid-a");
        HtmlRenderShape b = FindGridShape(rendered, "span#inline-grid-b");
        HtmlRenderText before = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("Before", StringComparison.Ordinal));
        HtmlRenderText after = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("After", StringComparison.Ordinal));

        Assert.True(a.X > before.X);
        Assert.Equal(a.X + 30D, b.X, 3);
        Assert.True(after.X > b.X);
        Assert.Contains(rendered.Pages[0].Visuals, visual => visual.Source == "span#inline-grid" && visual.LinkUri == "https://example.com/grid");
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridLayoutPending);
    }

    [Fact]
    public void HtmlInlineGrid_ShrinkWrapsIntrinsicTracksThroughTheSharedSizingPath() {
        const string html = """
            <p style="margin:0">Before <span style="display:inline-grid;grid-template-columns:min-content max-content">
              <span id="inline-intrinsic-a" style="background:#ff0000">longestword tail</span>
              <span id="inline-intrinsic-b" style="background:#0000ff">two words together</span>
            </span> After</p>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 320D);
        HtmlRenderShape first = FindGridShape(rendered, "span#inline-intrinsic-a");
        HtmlRenderShape second = FindGridShape(rendered, "span#inline-intrinsic-b");
        HtmlRenderText after = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("After", StringComparison.Ordinal));

        Assert.True(first.Width > 1D);
        Assert.Equal(first.X + first.Width, second.X, 3);
        Assert.True(after.X >= second.X + second.Width);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported);
    }

    [Fact]
    public void HtmlInlineGrid_AutoTrackUsesMaxContentWhenLineHasRoom() {
        const string html = """
            <p style="margin:0"><span style="display:inline-grid;grid-template-columns:auto">
              <span id="auto-inline-cell" style="background:#ff0000">two words together</span>
            </span> After</p>
            """;

        HtmlRenderDocument rendered = RenderGrid(html, 320D);
        HtmlRenderShape cell = FindGridShape(rendered, "span#auto-inline-cell");
        HtmlRenderText after = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("After", StringComparison.Ordinal));

        Assert.True(cell.Width > 100D, $"The auto track collapsed to min-content width: {cell.Width}.");
        Assert.True(after.X >= cell.X + cell.Width);
    }

    [Fact]
    public void HtmlGrid_DiagnosesUnsupportedValuesAndBoundsTrackExpansion() {
        const string html = """
            <div style="display:grid;width:200px;grid-template-columns:subgrid;grid-auto-flow:sideways">
              <div style="grid-column-start:named">One</div><div>Two</div>
            </div>
            """;
        HtmlRenderDocument rendered = RenderGrid(html, 220D);

        Assert.Equal(3, rendered.Diagnostics.Count(diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridValueUnsupported));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.GridLayoutPending);

        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 220D, Margins = HtmlRenderMargins.All(0D), MaxGridTracks = 2 };
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlRenderTestDriver.Render("<div style='display:grid;grid-template-columns:repeat(3,1fr)'><span>A</span></div>", options));
        Assert.Equal(HtmlRenderDiagnosticCodes.GridTrackLimitExceeded, exception.Code);
    }

    [Fact]
    public void HtmlGrid_BoundsAuthoredLineNumbersBeforeIntegerArithmetic() {
        var options = new HtmlRenderOptions { MaxGridTracks = 16 };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlRenderTestDriver.Render("<div style='display:grid'><span style='grid-column:2147483647 / span 2'>A</span></div>", options));

        Assert.Equal(HtmlRenderDiagnosticCodes.GridTrackLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlRenderOptions.MaxGridTracks), exception.LimitName);
    }

    [Theory]
    [InlineData("<b style='grid-row:1000000'>A</b>", "")]
    [InlineData("<b style='grid-row:span 100000'>A</b>", "")]
    // No single style exceeds the limit here, but the rows that the spans leave empty add up below row 200.
    [InlineData("<b style='grid-row:200'>A</b>", "<b style='grid-row:span 3'>B</b>")]
    public void HtmlGrid_StopsAtEmptyRowsThatStylesCreate(string first, string repeated) {
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => HtmlRenderTestDriver.Render(
            "<div style='display:grid'>" + first + string.Concat(Enumerable.Repeat(repeated, 200)) + "</div>", new HtmlRenderOptions()));

        Assert.Equal(HtmlRenderDiagnosticCodes.GridTrackLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlRenderOptions.MaxGridTracks), exception.LimitName);
    }

    [Fact]
    public void HtmlGrid_ColumnFlowAcceptsItemSpansBeyondExplicitRows() {
        const string html = "<div style='display:grid;grid-auto-flow:column;grid-template-rows:20px;grid-auto-rows:20px'>"
            + "<span id='tall' style='grid-row:span 2;background:red'>A</span></div>";

        HtmlRenderDocument rendered = RenderGrid(html, 100D);

        Assert.Equal(40D, FindGridShape(rendered, "span#tall").Height, 3);
    }

    [Fact]
    public void HtmlGrid_Charges_Dense_Auto_Placement_Probes_To_The_Layout_Budget() {
        var html = new StringBuilder("<div style='display:grid;grid-template-columns:repeat(32,1fr);grid-auto-flow:row dense'>");
        for (int index = 0; index < 256; index++) html.Append("<span>").Append(index).Append("</span>");
        html.Append("</div>");

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlRenderTestDriver.Render(html.ToString(), new HtmlRenderOptions { MaxLayoutOperations = 4_000 }));

        Assert.Equal(HtmlRenderDiagnosticCodes.LayoutOperationLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlRenderOptions.MaxLayoutOperations), exception.LimitName);
    }

    [Fact]
    public void HtmlGrid_HandlesManyItemsSharingOneRowWithoutQuadraticOccupancyScans() {
        const int itemCount = 2048;
        var html = new StringBuilder("<div style='display:grid;grid-template-columns:1fr;grid-template-rows:20px'>");
        for (int index = 0; index < itemCount; index++) {
            html.Append("<span style='grid-row:1;grid-column:1'>x</span>");
        }
        html.Append("</div>");

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            html.ToString(),
            new HtmlRenderOptions {
                Mode = HtmlRenderMode.Continuous,
                ViewportWidth = 100D,
                Margins = HtmlRenderMargins.All(0D),
                MaxLayoutOperations = 100_000
            });

        Assert.Single(rendered.Pages);
        Assert.DoesNotContain(
            rendered.Diagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.LayoutOperationLimitExceeded);
    }

    private static HtmlRenderDocument RenderGrid(string html, double viewportWidth) =>
        HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = viewportWidth, Margins = HtmlRenderMargins.All(0D) });

    private static HtmlRenderShape FindGridShape(HtmlRenderDocument rendered, string source) =>
        Assert.Single(rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderShape>(), shape => shape.Source == source && shape.Shape.FillColor.HasValue);
}
