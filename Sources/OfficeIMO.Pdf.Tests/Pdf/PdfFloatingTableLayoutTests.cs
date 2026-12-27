using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public class PdfFloatingTableLayoutTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FloatingTableKeepWithNextTransfersFullWidthFloatAndClearedLineTogether(bool importedMultipleSpacing) {
        var style = Floating(320, 70); style.KeepWithNext = true;
        var paragraphStyle = importedMultipleSpacing
            ? new PdfParagraphStyle { FontSize = global::OfficeIMO.OfficeLength.Points(10D), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D),
                LayoutLineSpacing = PdfLineSpacing.Multiple(2.8D).WithFontLineBoxBaseline(1.4D) }
            : new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D) };
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240)).Canvas(c => c.Text("before", global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20))).Spacer(80)
            .Table(new[] { new[] { "floating" } }, style: style)
            .Paragraph(p => p.AddText("below"), style: paragraphStyle).ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text == "floating");
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "floating");
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "below");
    }

    [Fact]
    public void KeptTableMovesWithAChainOfVerySmallLines() {
        var line = new PdfParagraphStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(1D), LineSpacing = OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(1.5D)), KeepWithNext = true,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
        };
        var style = Floating(); style.Position = null; style.KeepWithNext = true;
        var document = PdfDocument.Create(Options(2000)).Paragraph(p => p.AddText("top")).Spacer(1200).Table(new[] { new[] { "table" } }, style: style);
        for (int index = 0; index < 300; index++) document.Paragraph(p => p.AddText("x"), style: line);
        var end = Floating(120, 400); end.Position = null;
        using var pdf = PdfPigDocument.Open(document.Table(new[] { new[] { "end" } }, style: end).ToBytes());
        foreach (string text in new[] { "table", "end" })
            Assert.Equal(new[] { 2 }, pdf.GetPages().SelectMany(page => page.GetWords().Where(word => word.Text == text).Select(_ => page.Number)));
    }

    [Fact]
    public void OuterKeptFlowAccountsForNestedKeptFlowClearance() {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240)).Canvas(c => c.Text("before", global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(20))).Spacer(60).Flow(flow => {
            flow.Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = Floating(100, 70) });
            flow.Flow(nested => nested.Paragraph(p => p.AddText("below"), style: new PdfParagraphStyle { LineHeight = 3.75, SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) }),
                new PdfFlowOptions { KeepTogether = true });
        }, new PdfFlowOptions { KeepTogether = true }).ToBytes());
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text == "floating");
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "floating");
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "below");
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void TrailingFloatingBookmarksStayAtExplicitPageAndSectionBoundaries(int boundary) {
        var document = PdfDocument.Create(Options(240));
        if (boundary == 0) document.Compose(builder => builder.Page(page => page.Content(content => content
            .Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = Floating() }).Bookmark("target"))));
        else document.Table(new[] { new[] { "floating" } }, style: Floating()).Bookmark("target")
            .Section("next", _ => { }, new PdfSectionOptions { StartOnNewPage = true });
        var destination = Assert.Single(PdfInspector.Inspect(document.Paragraph(p => p.AddText("later")).ToBytes()).NamedDestinations.Where(d => d.Name == "target"));
        Assert.Equal(1, destination.PageNumber);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void TransparentNestedFlowsPreserveFloatingGeometry(int kind) {
        void Paint(PdfContentBuilder content) => content.Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = Floating(100, 70) });
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240)).Spacer(60).Flow(flow => {
            if (kind == 0) flow.Semantic(PdfSemanticRole.Section, Paint);
            else if (kind == 1) flow.Layer("float", Paint);
            else flow.Flow(Paint);
            flow.Paragraph(p => p.AddText("alongside"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) });
        }, new PdfFlowOptions { KeepTogether = true, OverflowBehavior = PdfFlowOverflowBehavior.Skip }).ToBytes());
        Assert.Contains(pdf.GetPage(1).GetWords(), w => w.Text == "alongside");
    }

    [Theory]
    [InlineData(PdfFlowOverflowBehavior.Skip)]
    [InlineData(PdfFlowOverflowBehavior.MoveToNextPage)]
    public void FloatingClearanceIsIncludedExactlyOnceInFlowMeasurement(PdfFlowOverflowBehavior overflow) {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240)).Spacer(60).Flow(flow => {
            flow.Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = Floating(320, 70) });
            flow.Paragraph(p => p.AddText("below"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) });
        }, new PdfFlowOptions { OverflowBehavior = overflow }).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(1).GetWords(), w => w.Text == "below");
    }

    [Fact]
    public void FloatingTableOwnKeepWithNextMeasuresUnionWithFollowingText() {
        var style = Floating(100, 60); style.KeepWithNext = true;
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240)).Spacer(100)
            .Table(new[] { new[] { "floating" } }, style: style)
            .Paragraph(p => p.AddText("alongside"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) }).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(1).GetWords(), w => w.Text == "alongside");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PendingFloatBookmarkStaysBeforeExplicitPageBoundary(bool pageBlock) {
        var document = PdfDocument.Create(Options(240)).Table(new[] { new[] { "floating" } }, style: Floating()).Bookmark("target");
        if (pageBlock) document.Compose(builder => builder.Page(page => page.Content(content => content.Paragraph(p => p.AddText("later")))));
        else document.PageBreak().Paragraph(p => p.AddText("later"));
        var destination = Assert.Single(PdfInspector.Inspect(document.ToBytes()).NamedDestinations);
        Assert.Equal(1, destination.PageNumber);
        Assert.Equal(200, destination.DestinationTop!.Value, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PageAnchoredRowCannotUseHeightAbovePositiveOffset(bool deferred) {
        var style = Floating(120, 230);
        style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalOffset: global::OfficeIMO.OfficeLength.Points(20));
        var document = PdfDocument.Create(Options(240));
        if (deferred) document.TableDeferred(() => new[] { new[] { "too tall" } }, batchSize: 1, style: style);
        else document.Table(new[] { new[] { "too tall" } }, style: style);
        Assert.Throws<System.ArgumentException>(() => document.ToBytes());
    }

    // The page is 500 points high. Both rows need the table to move up to the text's bottom edge; a row after a page break is not there to move it.
    [Theory]
    [InlineData(false, 140)]
    [InlineData(true, 60)]
    public void PageAnchoredWordTableMovesUpOnlyForTheRowsBeforeAPageBreak(bool pageBreak, double expected) {
        var style = Floating(120, 40);
        style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(100) };
        style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalOffset: global::OfficeIMO.OfficeLength.Points(440)) { UsesWordOutsideEdges = true, SplitsAtTextBottom = false };
        if (pageBreak) style.RowPageBreakBefore = new[] { false, true };
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "FIRST" }, new[] { "SECOND" } }, style: style).ToBytes());
        Assert.Equal(pageBreak, !pdf.GetPage(1).Text.Contains("SECOND"));
        Assert.InRange(pdf.GetPage(1).GetWords().Single(word => word.Text == "FIRST").BoundingBox.Top, expected - 20D, expected);
    }

    [Theory]
    [InlineData(PdfFlowOverflowBehavior.Skip)]
    [InlineData(PdfFlowOverflowBehavior.MoveToNextPage)]
    [InlineData(PdfFlowOverflowBehavior.Continue)]
    public void ConstrainedFlowMeasuresSideBySideFloatWithoutIgnoredSpacing(PdfFlowOverflowBehavior overflow) {
        var style = Floating(100, 70); style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(100); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(100);
        var capture = new PdfLayoutPositionCapture();
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240)).Spacer(60).Flow(flow => {
            flow.Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = style });
            flow.Paragraph(p => p.AddText("alongside"), style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) });
        }, new PdfFlowOptions { KeepTogether = true, OverflowBehavior = overflow }, capture: capture).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(1).GetWords(), w => w.Text == "alongside");
        Assert.Contains(pdf.GetPage(1).GetWords(), w => w.Text == "floating");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CaptureIncludesContinuedTextBeforeFloatOnFinalPage(bool heading) {
        var capture = new PdfLayoutPositionCapture();
        string text = string.Join("\n", Enumerable.Range(0, heading ? 8 : 15).Select(i => "line" + i));
        byte[] bytes = PdfDocument.Create(Options(240)).Flow(flow => {
            if (heading) flow.H1(text);
            else flow.Paragraph(p => p.AddText(text), style: new PdfParagraphStyle { LineHeight = 1, SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) });
            flow.Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = Floating(120, 30) });
        }, capture: capture).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.True(pdf.NumberOfPages > 1);
        var finalPage = pdf.GetPage(pdf.NumberOfPages);
        var firstContinuedWord = finalPage.GetWords().First(word => word.Text.StartsWith("line"));
        var region = capture.Regions.Single(item => item.PageNumber == pdf.NumberOfPages);
        Assert.Equal(320, region.Width.ToPoints(), 3);
        Assert.True(region.Y.ToPoints() + region.Height.ToPoints() >= firstContinuedWord.BoundingBox.Top);
        var floating = finalPage.GetWords().Single(word => word.Text == "floating");
        Assert.True(region.Y.ToPoints() <= floating.BoundingBox.Bottom);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void FloatingBookmarkResolvesAtFirstColumnOrCanvasContent(int kind) {
        var document = PdfDocument.Create(Options(240)).Table(new[] { new[] { "floating" } }, style: Floating(320, 80))
            .Bookmark("target");
        if (kind == 0) document.Columns(columns => columns.H1("first"));
        else if (kind == 1) document.Columns(columns => columns.Rectangle(global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(20)));
        else document.Canvas(canvas => canvas.Text("first", global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(130), global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(20)));
        byte[] bytes = document.PageBreak().Paragraph(p => p.AddText("later")).ToBytes();
        var destination = Assert.Single(PdfInspector.Inspect(bytes).NamedDestinations);
        Assert.Equal(1, destination.PageNumber);
        Assert.InRange(destination.DestinationTop!.Value, 100, 130);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void MultiPageFloatOnlyCaptureExcludesUnusedFlowFrame(bool deferred, bool nested) {
        var capture = new PdfLayoutPositionCapture();
        var rows = new[] { new[] { "first" }, new[] { "second" } };
        var style = Floating(120, 90);
        System.Action<PdfContentBuilder> table = flow => {
            if (deferred) flow.DeferredTable(() => rows, batchSize: 1, style: style);
            else flow.Table(rows, new PdfTableOptions { Style = style });
        };
        var document = PdfDocument.Create(Options(240));
        if (nested) document.Flow(flow => flow.Flow(table), capture: capture);
        else document.Flow(table, capture: capture);
        document.ToBytes();
        Assert.Equal(2, capture.Regions.Count);
        Assert.All(capture.Regions, region => {
            Assert.Equal(120, region.Width.ToPoints(), 3);
            Assert.Equal(90, region.Height.ToPoints(), 3);
            Assert.Equal(110, region.Y.ToPoints(), 3);
        });
    }

    [Fact]
    public void AutomaticColumnsAssignSourceOrderAfterFloatClearance() {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240))
            .Table(new[] { new[] { "floating" } }, style: Floating(320, 80))
            .Columns(columns => {
                for (int index = 0; index < 12; index++) columns.Paragraph(p => p.AddText("item" + index),
                    style: new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0), LineHeight = 1 });
            }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false }).ToBytes());
        var first = pdf.GetPage(1).GetWords().Where(w => w.Text.StartsWith("item")).Select(w => int.Parse(w.Text.Substring(4))).OrderBy(i => i).ToArray();
        Assert.Equal(Enumerable.Range(0, first.Length), first);
        Assert.Equal(12, pdf.GetPages().SelectMany(page => page.GetWords()).Count(w => w.Text.StartsWith("item")));
        Assert.All(pdf.GetPage(1).GetWords().Where(w => w.Text.StartsWith("item")), word => Assert.True(word.BoundingBox.Top < 121));
    }

    [Theory]
    [InlineData(PdfTableVerticalAlignment.Inside, true)]
    [InlineData(PdfTableVerticalAlignment.Outside, false)]
    public void VerticalInsideOutsideUsesPhysicalPageParity(PdfTableVerticalAlignment alignment, bool oddTop) {
        var style = Floating(120, 50);
        style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Margin, verticalAlignment: alignment);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options())
            .Table(new[] { new[] { "odd" } }, style: style).PageBreak()
            .Table(new[] { new[] { "even" } }, style: style).ToBytes());
        Assert.Equal(oddTop, pdf.GetPage(1).GetWords().Single(w => w.Text == "odd").BoundingBox.Top > 300);
        Assert.Equal(!oddTop, pdf.GetPage(2).GetWords().Single(w => w.Text == "even").BoundingBox.Top > 300);
    }

    [Fact]
    public void OffsetFullWidthFloatDoesNotSplitKeptParagraph() {
        var style = Floating(320, 90); style.Position = new PdfTablePosition(verticalOffset: global::OfficeIMO.OfficeLength.Points(25));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240)).Table(new[] { new[] { "floating" } }, style: style)
            .Paragraph(p => p.AddText("first\nsecond\nthird\nfourth\nfifth"), style: new PdfParagraphStyle { KeepTogether = true }).ToBytes());
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), w => w.Text == "first");
        Assert.Equal(5, pdf.GetPage(2).GetWords().Count());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StandaloneBookmarkFollowsActualParagraphPlacement(bool movePage) {
        var style = Floating(320, movePage ? 145 : 80);
        var document = PdfDocument.Create(Options(240)).Table(new[] { new[] { "floating" } }, style: style)
            .Bookmark("target");
        byte[] bytes = document.Paragraph(p => p.AddText("targetword"), style: new PdfParagraphStyle {
            // A 15.4-point line cannot fit in the 15 points remaining below the tall float.
            FontSize = global::OfficeIMO.OfficeLength.Points(11), LineHeight = 1.4, SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        }).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        var destination = Assert.Single(PdfInspector.Inspect(bytes).NamedDestinations);
        Assert.Equal(movePage ? 2 : 1, destination.PageNumber);
        var word = pdf.GetPage(destination.PageNumber!.Value).GetWords().Single(w => w.Text == "targetword");
        Assert.InRange(destination.DestinationTop!.Value - word.BoundingBox.Top, 0, 12);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CapturedFlowIncludesFloatingTablePaintedBounds(bool nested) {
        var capture = new PdfLayoutPositionCapture();
        var style = Floating(120, 80); style.Position = new PdfTablePosition(verticalOffset: global::OfficeIMO.OfficeLength.Points(50));
        var document = PdfDocument.Create(Options());
        if (nested) document.Flow(flow => flow.Flow(inner => inner.Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = style })), capture: capture);
        else document.Flow(flow => flow.Table(new[] { new[] { "floating" } }, new PdfTableOptions { Style = style }), capture: capture);
        document.ToBytes();
        var region = Assert.Single(capture.Regions);
        Assert.Equal(80, region.Height.ToPoints(), 3);
        Assert.Equal(120, region.Width.ToPoints(), 3);
        Assert.Equal(330, region.Y.ToPoints(), 3);
    }

    [Theory]
    [InlineData(PdfTableVerticalAlignment.Center)]
    [InlineData(PdfTableVerticalAlignment.Bottom)]
    [InlineData(PdfTableVerticalAlignment.Inside)]
    [InlineData(PdfTableVerticalAlignment.Outside)]
    public void DeferredFloatingTablesRejectAlignmentThatRequiresTotalHeight(PdfTableVerticalAlignment alignment) {
        var style = Floating(120, 30);
        style.Position = new PdfTablePosition(verticalAlignment: alignment);
        var document = PdfDocument.Create(Options()).TableDeferred(() => new[] { new[] { "one" }, new[] { "two" } }, batchSize: 1, style: style);
        Assert.Throws<System.ArgumentException>(() => document.ToBytes());
    }
    private static PdfCreateOptions Options(double height = 500) => new() {
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(height)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
        }
    };
    private static PdfTableStyle Floating(double width = 120, double height = 80) => new() {
        HeaderRowCount = 0, ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(width) }, MinRowHeight = global::OfficeIMO.OfficeLength.Points(height),
        Position = new PdfTablePosition()
    };

    // Tables that may not overlap keep their borders apart as well. The later table moves below the earlier one, which stands 150 to 230 points down the page.
    [Theory]
    [InlineData(228, 6, 0)]
    [InlineData(68, 0, 6)]
    public void FloatingTableMovesWhereOnlyItsBorderReachesIntoAnEarlierOne(double offset, double top, double bottom) {
        double Place(double from) {
            var first = Floating(); first.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalOffset: OfficeLength.Points(150), allowOverlap: false);
            var second = Floating(); second.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalOffset: OfficeLength.Points(from), allowOverlap: false).WithBorderOutsets(top, bottom);
            using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "first" } }, style: first).Table(new[] { new[] { "second" } }, style: second).ToBytes());
            return pdf.GetPage(1).GetWords().Single(word => word.Text == "second").BoundingBox.Bottom;
        }
        Assert.Equal(Place(230), Place(offset), 2);
    }

    [Fact]
    public void FloatingTableDoesNotSplitKeptParagraph() {
        byte[] bytes = PdfDocument.Create(Options(240)).Spacer(70)
            .Table(new[] { new[] { "floating" } }, style: Floating(200, 75))
            .Paragraph(paragraph => paragraph.AddText(string.Join(" ", Enumerable.Range(1, 20).Select(index => "word" + index))),
                style: new PdfParagraphStyle { KeepTogether = true }).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text.StartsWith("word"));
        Assert.Equal(20, pdf.GetPage(2).GetWords().Count(word => word.Text.StartsWith("word")));
    }

    [Fact]
    public void KeptParagraphIgnoresDiscardedRowAfterTrailingBreak() {
        var style = new PdfParagraphStyle {
            KeepTogether = true,
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240))
            .Table(new[] { new[] { "floating" } }, style: Floating(120, 150))
            .Spacer(140)
            .Paragraph(paragraph => paragraph.AddText("kept\n"), style: style).ToBytes());

        var page = Assert.Single(pdf.GetPages());
        Assert.Contains(page.GetWords(), word => word.Text == "kept");
    }

    [Fact]
    public void KeptGroupMeasuresFollowingTextWithoutPictureLeftOnSourcePage() {
        var canvas = new PdfPageCanvas();
        canvas.Image(global::OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(2, 2),
            global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0),
            global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(130));
        var anchor = new PdfParagraphStyle { SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) };
        anchor.AnchoredCanvas = new PdfCanvasBlock(new PdfCanvasItem[] {
            new PdfCanvasAnchoredImageItem(new object(), new PdfCanvasBlock(canvas.Items), 320, 130,
                new PdfAnchoredImagePosition(40, 74, false, 40, false),
                new PdfImageTextExclusion(PdfImageTextWrapKind.TopAndBottom, PdfImageTextWrapSide.BothSides, 0, 0, 0, distanceBottom: 160))
        });
        var kept = new PdfParagraphStyle { KeepWithNext = true, SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) };
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(240))
            .Paragraph(paragraph => paragraph.AddText("anchor"), style: anchor)
            .Table(new[] { new[] { "floating" } }, style: Floating(100, 30))
            .Paragraph(paragraph => paragraph.AddText("kept"), style: kept)
            .Paragraph(paragraph => paragraph.AddText("follower")).ToBytes());

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Single(pdf.GetPage(1).GetImages());
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text == "kept");
        Assert.Equal(new[] { "kept", "follower" }, pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void KeptGroupMovesWhenAnExistingFloatBlocksJustTheFollowingText(bool shorterFirstPage) {
        var table = Floating(320, 30);
        table.Position = new PdfTablePosition(verticalOffset: global::OfficeIMO.OfficeLength.Points(16));
        var kept = new PdfParagraphStyle { KeepWithNext = true, SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) };
        var document = PdfDocument.Create(Options(240));
        if (shorterFirstPage) document.Header(header => header.FirstPageContent(
            content => content.Spacer(global::OfficeIMO.OfficeLength.Points(80)), global::OfficeIMO.OfficeLength.Points(20)));
        string[] followingLines = shorterFirstPage ? new[] { "one", "two", "three", "four", "five", "six" } : new[] { "follower" };
        using var pdf = PdfPigDocument.Open(document.Spacer(shorterFirstPage ? 50 : 110)
            .Table(new[] { new[] { "floating" } }, style: table)
            .Paragraph(paragraph => paragraph.AddText("kept"), style: kept)
            .Paragraph(paragraph => paragraph.AddText(string.Join("\n", followingLines)),
                style: new PdfParagraphStyle { KeepTogether = true }).ToBytes());

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal("floating", Assert.Single(pdf.GetPage(1).GetWords()).Text);
        Assert.Equal(new[] { "kept" }.Concat(followingLines), pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    [Fact]
    public void KeptGroupUsesMirroredMarginsToMeasureFollowingPicture() {
        var options = Options(240);
        options.MarginRight = global::OfficeIMO.OfficeLength.Points(160);
        options.MirrorMargins = true;
        var canvas = new PdfPageCanvas();
        canvas.Image(global::OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(2, 2),
            global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0),
            global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(158));
        var follower = new PdfParagraphStyle();
        follower.AnchoredCanvas = new PdfCanvasBlock(new PdfCanvasItem[] {
            new PdfCanvasAnchoredImageItem(new object(), new PdfCanvasBlock(canvas.Items), 200, 158,
                new PdfAnchoredImagePosition(40, 40, false, 40, false),
                new PdfImageTextExclusion(PdfImageTextWrapKind.Square, PdfImageTextWrapSide.BothSides, 0, 0, 0, distanceBottom: 40))
        });
        var table = Floating(200, 30);
        table.Position = new PdfTablePosition(verticalOffset: global::OfficeIMO.OfficeLength.Points(16));
        var kept = new PdfParagraphStyle { KeepWithNext = true, SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) };
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(options).Spacer(110)
            .Table(new[] { new[] { "floating" } }, style: table)
            .Paragraph(paragraph => paragraph.AddText("kept"), style: kept)
            .Paragraph(paragraph => paragraph.AddText("follower"), style: follower).ToBytes());

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal("floating", Assert.Single(pdf.GetPage(1).GetWords()).Text);
        var words = pdf.GetPage(2).GetWords().ToArray();
        Assert.Equal(new[] { "kept", "follower" }, words.Select(word => word.Text));
        Assert.True(words[0].BoundingBox.Left >= 239);
        Assert.True(words[1].BoundingBox.Left >= 239);
    }

    [Theory]
    [InlineData((int)PdfKeepTogetherOverflowBehavior.Reject, false)]
    [InlineData((int)PdfKeepTogetherOverflowBehavior.SplitAcrossFrames, false)]
    [InlineData((int)PdfKeepTogetherOverflowBehavior.SplitAcrossPages, false)]
    [InlineData((int)PdfKeepTogetherOverflowBehavior.Reject, true)]
    public void KeptParagraphRewrapsAtFullWidthWhenItCannotFitBesideTallTable(int overflow, bool keepWithNext) {
        string[] words = Enumerable.Range(1, 45).Select(index => "word" + index).ToArray();
        var style = new PdfParagraphStyle {
            KeepTogether = !keepWithNext,
            KeepWithNext = keepWithNext,
            KeepTogetherOverflow = (PdfKeepTogetherOverflowBehavior)overflow
        };
        var document = PdfDocument.Create(Options(260))
            .Table(new[] { new[] { "floating" } }, style: Floating(260, 165))
            .Paragraph(paragraph => paragraph.AddText(string.Join(" ", words)), style: style);
        if (keepWithNext) document.Paragraph(paragraph => paragraph.AddText("follower"));
        using var pdf = PdfPigDocument.Open(document.ToBytes());

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal("floating", Assert.Single(pdf.GetPage(1).GetWords()).Text);
        Assert.Equal(keepWithNext ? words.Concat(new[] { "follower" }) : words,
            pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    [Fact]
    public void WideInlineElementMovesToTheOtherSideAfterText() {
        var table = Floating(90, 80);
        table.Position = new PdfTablePosition(horizontalOffset: global::OfficeIMO.OfficeLength.Points(70));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options())
            .Table(new[] { new[] { "floating" } }, style: table)
            .Paragraph(paragraph => {
                paragraph.AddText("before");
                paragraph.AddInline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(110),
                    global::OfficeIMO.OfficeLength.Points(10), background: global::OfficeIMO.OfficeColor.Black));
                paragraph.AddText("after");
            }).ToBytes());

        var words = pdf.GetPage(1).GetWords().ToList();
        var before = words.Single(word => word.Text == "before");
        var after = words.Single(word => word.Text == "after");
        Assert.InRange(before.BoundingBox.Left, 40, 110);
        Assert.InRange(after.BoundingBox.Left, 310, 360);
        Assert.Equal(before.BoundingBox.Bottom, after.BoundingBox.Bottom, 2);
    }

    [Fact]
    public void TallInlineElementAdvancesWhenNewRowHeightInvalidatesSecondInterval() {
        var right = Floating(50, 17);
        right.Position = new PdfTablePosition(horizontalOffset: global::OfficeIMO.OfficeLength.Points(210));
        var lower = Floating(170, 50);
        lower.Position = new PdfTablePosition(verticalOffset: global::OfficeIMO.OfficeLength.Points(20));
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options())
            .Table(new[] { new[] { "right" } }, style: right)
            .Table(new[] { new[] { "lower" } }, style: lower)
            .Paragraph(paragraph => {
                paragraph.AddText("before");
                paragraph.AddInline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(100),
                    global::OfficeIMO.OfficeLength.Points(32), background: global::OfficeIMO.OfficeColor.Black));
                paragraph.AddText("after");
            }).ToBytes());

        var words = Assert.Single(pdf.GetPages()).GetWords().ToArray();
        var before = Assert.Single(words, word => word.Text == "before");
        var after = Assert.Single(words, word => word.Text == "after");
        Assert.InRange(before.BoundingBox.Bottom - after.BoundingBox.Bottom, 16, 52);
    }

    [Theory]
    [InlineData("before")]
    [InlineData("word1 word2 word3")]
    public void WideInlineElementOnNextPageLeavesTheAcceptedTextRowBesideTheTable(string text) {
        var table = Floating(160, 25);
        table.Position = new PdfTablePosition(horizontalAlignment: global::OfficeIMO.OfficeAlignment.Center);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(260)).Spacer(150)
            .Table(new[] { new[] { "floating" } }, style: table)
            .Paragraph(paragraph => {
                paragraph.AddText(text);
                paragraph.AddInline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(110),
                    global::OfficeIMO.OfficeLength.Points(10), background: global::OfficeIMO.OfficeColor.Black));
                paragraph.AddText("after");
            }, style: new PdfParagraphStyle { MinimumOrphanLines = 1, MinimumWidowLines = 1 }).ToBytes());

        Assert.Equal(2, pdf.NumberOfPages);
        var firstPageWords = pdf.GetPage(1).GetWords().Select(word => word.Text).ToList();
        Assert.All(text.Split(' '), word => Assert.Contains(word, firstPageWords));
        Assert.Equal("after", Assert.Single(pdf.GetPage(2).GetWords()).Text);
    }

    [Fact]
    public void WideInlineElementMovesBelowFloat() {
        byte[] bytes = PdfDocument.Create(Options())
            .Table(new[] { new[] { "floating" } }, style: Floating())
            .Paragraph(paragraph => { paragraph.AddInline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(250), global::OfficeIMO.OfficeLength.Points(20), background: global::OfficeIMO.OfficeColor.Black)); paragraph.AddText("after"); })
            .ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "after");
        Assert.True(pdf.GetPage(1).GetWords().Single(word => word.Text == "after").BoundingBox.Top < 380);
    }

    [Fact]
    public void DeferredBatchesShareOneAnchorAndRestoreFlow() {
        var style = Floating(120, 30);
        style.Position = new PdfTablePosition(PdfTableAnchor.Margin, PdfTableAnchor.Margin);
        byte[] bytes = PdfDocument.Create(Options())
            .TableDeferred(() => new[] { new[] { "one" }, new[] { "two" }, new[] { "three" } }, batchSize: 1, style: style)
            .Paragraph(paragraph => paragraph.AddText("following")).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        var words = pdf.GetPage(1).GetWords().ToList();
        var one = words.Single(word => word.Text == "one");
        var two = words.Single(word => word.Text == "two");
        var three = words.Single(word => word.Text == "three");
        var following = words.Single(word => word.Text == "following");
        Assert.True(one.BoundingBox.Bottom - two.BoundingBox.Bottom > 25);
        Assert.True(two.BoundingBox.Bottom - three.BoundingBox.Bottom > 25);
        Assert.True(following.BoundingBox.Left >= 160);
        Assert.True(following.BoundingBox.Top > three.BoundingBox.Top);
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DefaultTablesAvoidPriorFloatingBounds(bool deferred) {
        var document = PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: Floating());
        if (deferred) document.TableDeferred(() => new[] { new[] { "normal" } }, batchSize: 1);
        else document.Table(new[] { new[] { "normal" } });
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.True(pdf.GetPage(1).GetWords().Single(word => word.Text == "normal").BoundingBox.Top < 380);
    }

    [Fact]
    public void FloatingCaptionKeepsFollowingTextOutsideCaptionBounds() {
        var style = Floating(); style.Caption = "caption"; style.CaptionSpacingAfter = global::OfficeIMO.OfficeLength.Points(8);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: style)
            .Paragraph(paragraph => paragraph.AddText("following")).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.True(words.Single(word => word.Text == "following").BoundingBox.Left >= 160);
    }

    [Fact]
    public void BottomPageAnchorStaysOnItsPage() {
        var style = Floating();
        style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalAlignment: PdfTableVerticalAlignment.Bottom);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "bottom" } }, style: style).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.InRange(pdf.GetPage(1).GetWords().Single(word => word.Text == "bottom").BoundingBox.Top, 0, 85);
    }

    [Fact]
    public void ForbiddenFloatingOverlapMovesSecondTableBelowFirst() {
        var style = Floating(); style.Position = new PdfTablePosition(allowOverlap: false);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "first" } }, style: style)
            .Table(new[] { new[] { "second" } }, style: style).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.True(words.Single(word => word.Text == "first").BoundingBox.Bottom - words.Single(word => word.Text == "second").BoundingBox.Bottom >= 75);
    }

    [Fact]
    public void LaterWideInlineContentDoesNotDisplaceEarlierTextLines() {
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: Floating())
            .Paragraph(paragraph => {
                paragraph.AddText("early\nordinary\n");
                paragraph.AddInline(new PdfInlineBox(global::OfficeIMO.OfficeLength.Points(250), global::OfficeIMO.OfficeLength.Points(70), background: global::OfficeIMO.OfficeColor.Black));
                paragraph.AddText("late");
            }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        var early = words.Single(word => word.Text == "early");
        var ordinary = words.Single(word => word.Text == "ordinary");
        Assert.True(early.BoundingBox.Left >= 160);
        Assert.InRange(early.BoundingBox.Bottom - ordinary.BoundingBox.Bottom, 10, 22);
        Assert.True(early.BoundingBox.Top > 430);
    }

    [Fact]
    public void MirroredPositionReversesTheInsideEdgeOnEvenPages() {
        var style = Floating(); style.Position = new PdfTablePosition(mirrorHorizontalOnEvenPages: true);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "odd" } }, style: style)
            .PageBreak().Table(new[] { new[] { "even" } }, style: style).ToBytes());
        Assert.InRange(pdf.GetPage(1).GetWords().Single(word => word.Text == "odd").BoundingBox.Left, 40, 50);
        Assert.InRange(pdf.GetPage(2).GetWords().Single(word => word.Text == "even").BoundingBox.Left, 240, 250);
    }

    [Fact]
    public void EarlierTableForbidsOverlapWithLaterDefaultTable() {
        var first = Floating(); first.Position = new PdfTablePosition(allowOverlap: false);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "first" } }, style: first)
            .Table(new[] { new[] { "second" } }, style: Floating()).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.True(words.Single(word => word.Text == "first").BoundingBox.Bottom - words.Single(word => word.Text == "second").BoundingBox.Bottom >= 75);
    }

    [Theory]
    [InlineData(PdfTableVerticalAlignment.Bottom)]
    [InlineData(PdfTableVerticalAlignment.Center)]
    public void TallAnchoredTablesPaginateWithinPhysicalPage(PdfTableVerticalAlignment alignment) {
        var style = Floating(); style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalAlignment: alignment);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(Enumerable.Range(0, 8).Select(index => new[] { "row" + index }).ToArray(), style: style).ToBytes());
        Assert.True(pdf.NumberOfPages >= 2);
        var words = Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords()).ToList();
        Assert.Equal(8, words.Count(word => word.Text.StartsWith("row")));
        Assert.All(words, word => Assert.InRange(word.BoundingBox.Top, 0, 500));
    }

    [Fact]
    public void AutomaticTablePageMoveRecalculatesInsideEdge() {
        var style = Floating(); style.KeepTogether = true;
        style.Position = new PdfTablePosition(mirrorHorizontalOnEvenPages: true);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Paragraph(paragraph => paragraph.AddText("intro")).Spacer(350).Table(new[] { new[] { "even" } }, style: style).ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.InRange(pdf.GetPage(2).GetWords().Single(word => word.Text == "even").BoundingBox.Left, 240, 250);
    }

    [Fact]
    public void DelimitedContinuationChunksRespectNarrowFloatingFrame() {
        var style = Floating(120, 220); style.Position = new PdfTablePosition(horizontalAlignment: OfficeAlignment.Right);
        const string token = "https://example.test/long_identifier_segment/another_long_identifier_segment/repeated_long_identifier_segment";
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: style)
            .Paragraph(paragraph => paragraph.AddText(token)).ToBytes());
        Assert.All(pdf.GetPage(1).GetWords().Where(word => word.Text != "floating" && word.BoundingBox.Top > 240),
            word => Assert.True(word.BoundingBox.Right <= 241));
    }

    [Fact]
    public void BottomAlignedContinuationIncludesRepeatedHeaderHeight() {
        var style = Floating(); style.HeaderRowCount = 1; style.RepeatHeaderRowCount = 1;
        style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalAlignment: PdfTableVerticalAlignment.Bottom);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(Enumerable.Range(0, 8).Select(index => new[] { "row" + index }).ToArray(), style: style).ToBytes());
        Assert.True(pdf.NumberOfPages >= 2);
        var words = Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords()).ToList();
        Assert.All(words, word => Assert.InRange(word.BoundingBox.Bottom, 0, 500));
        Assert.Single(words, word => word.Text == "row7");
    }

    [Fact]
    public void WordRechecksWidthWhenItsNewLineEntersFloat() {
        var style = Floating(200, 220); style.Position = new PdfTablePosition(horizontalAlignment: OfficeAlignment.Right, verticalOffset: global::OfficeIMO.OfficeLength.Points(20));
        string pending = new string('W', 20);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: style)
            .Paragraph(paragraph => paragraph.AddText("prefixprefixprefixprefixprefix " + pending)).ToBytes());
        var word = pdf.GetPage(1).GetWords().Single(word => word.Text == pending);
        Assert.True(word.BoundingBox.Top <= 221, word.BoundingBox.ToString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DefaultPositionedStyleRetainsSharedFlowAnchor(bool deferred) {
        var options = Options(); options.DefaultTableStyle = Floating();
        var document = PdfDocument.Create(options).Table(new[] { new[] { "first" } });
        if (deferred) document.TableDeferred(() => new[] { new[] { "second" } }, batchSize: 1);
        else document.Table(new[] { new[] { "second" } });
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        var first = letters.Single(letter => letter.Value == "f");
        var second = letters.Single(letter => letter.Value == "s" && letter.Location.X == first.Location.X);
        Assert.Equal(first.Location.Y, second.Location.Y, 2);
    }

    [Fact]
    public void FlowRuleAndFormFieldStayBelowFloat() {
        byte[] bytes = PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: Floating())
            .HR().TextField("field", value: "value").ToBytes();
        var widget = Assert.Single(PdfInspector.Inspect(bytes).GetFormWidgets("field"));
        Assert.True(widget.Y2 <= 380);
    }

    [Fact]
    public void FlowAnnotationAvoidsAnOffsetFloat() {
        var style = Floating(); style.Position = new PdfTablePosition(verticalOffset: global::OfficeIMO.OfficeLength.Points(20));
        byte[] bytes = PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: style)
            .FreeTextAnnotation("note", 120, 40).ToBytes();
        Assert.True(Assert.Single(PdfInspector.Inspect(bytes).GetAnnotationsBySubtype("FreeText")).Y2 <= 360);
    }

    [Fact]
    public void AutomaticColumnsStayBelowFloat() {
        byte[] bytes = PdfDocument.Create(Options()).Table(new[] { new[] { "floating" } }, style: Floating())
            .Columns(columns => columns.Paragraph(paragraph => paragraph.AddText("column"))).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.True(pdf.GetPage(1).GetWords().Single(word => word.Text == "column").BoundingBox.Top <= 381);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ContinuedFloatIgnoresFlowSpacingAfter(bool deferred) {
        double LastBaseline(double spacing) {
            var style = Floating(); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacing);
            var rows = Enumerable.Range(0, 8).Select(index => new[] { "row" + index }).ToArray();
            var document = PdfDocument.Create(Options());
            if (deferred) document.TableDeferred(() => rows, batchSize: 3, style: style);
            else document.Table(rows, style: style);
            using var pdf = PdfPigDocument.Open(document.Paragraph(paragraph => paragraph.AddText("after")).ToBytes());
            return pdf.GetPage(pdf.NumberOfPages).GetWords().Single(word => word.Text == "after").BoundingBox.Top;
        }
        Assert.Equal(LastBaseline(0), LastBaseline(50), 2);
    }

    [Theory]
    [InlineData(PdfTableAnchor.Margin, 44)]
    [InlineData(PdfTableAnchor.Flow, 174)]
    public void NestedTablesDistinguishPageMarginAndFlowAnchors(PdfTableAnchor anchor, double expected) {
        var table = Floating(); table.Position = new PdfTablePosition(horizontalAnchor: anchor);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Panel(panel => panel.Table(new[] { new[] { "nested" } }, new PdfTableOptions { Style = table }),
            new PdfPanelStyle { MaxWidth = global::OfficeIMO.OfficeLength.Points(200), Alignment = OfficeAlignment.Right, Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(0)), KeepTogether = false }).ToBytes());
        Assert.Equal(expected, pdf.GetPage(1).GetWords().Single(word => word.Text == "nested").BoundingBox.Left, 1);
    }

    [Fact]
    public void RowColumnRejectsPositionedTableInsteadOfIgnoringIt() {
        var document = PdfDocument.Create(Options()).Compose(builder => builder.Page(page => page.Content(content =>
            content.Row(row => row.PercentColumn(100, column => column.Table(new[] { new[] { "nested" } }, new PdfTableOptions { Style = Floating() }))))));
        Assert.Throws<System.NotSupportedException>(() => document.ToBytes());
    }

    [Fact]
    public void FlowSpacingDoesNotChangeBottomAnchorOrForceExtraPage() {
        var style = Floating(); style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(50); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(50); style.KeepTogether = true;
        style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Page, verticalAlignment: PdfTableVerticalAlignment.Bottom);
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { "bottom" } }, style: style).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.InRange(pdf.GetPage(1).GetWords().Single(word => word.Text == "bottom").BoundingBox.Top, 0, 85);
    }

}
