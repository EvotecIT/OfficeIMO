using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfLayoutControlTests {
    private static readonly string LongText = string.Join(" ", Enumerable.Range(1, 150).Select(index => "word" + index));

    [Fact]
    public void RotatedElementMovesWholeToTheNextPageWithItsLinkAndStructure() {
        var capture = new PdfLayoutPositionCapture();
        byte[] bytes = Create(content => content
            .Rectangle(Points(60), Points(110), OfficeColor.Black)
            .Flow(flow => flow.Element(element => element.Rotate(90).Content(box => box
                .Paragraph("Before the link")
                .Paragraph(paragraph => paragraph.AddHyperlink("turned link", "https://example.com/")))), capture: capture)
            .Paragraph("After"));

        Assert.Equal(2, capture.Last!.PageNumber);
        PdfLinkAnnotation link = Assert.Single(PdfInspector.Inspect(bytes).LinkAnnotations);
        Assert.Equal(2, link.PageNumber);
        Assert.True(link.Height > link.Width, "A link on a quarter turn covers a tall rectangle.");
        PdfTextSpan text = FindText(bytes, 2, "turned");
        Assert.InRange(text.X, link.X1 - 1D, link.X2 + 1D);
        Assert.InRange(text.Y, link.Y1 - 1D, link.Y2 + 1D);
        // Clockwise: the first paragraph is to the right of the second.
        Assert.True(FindText(bytes, 2, "Before").X > text.X);
        Assert.Equal(new[] { "Before the link", "turned", "link", "After" }, ReadTaggedText(bytes, 2).Where(value => value.Length > 0));
    }

    [Fact]
    public void QuarterTurnKeepsFormFieldsFillableAndOtherAnglesAreRejected() {
        PdfDocument Build(double degrees) => CreateDocument(content => content
            .Element(element => element.Rotate(degrees).Content(box => box.TextField("name", Points(80), Points(20), "value"))));

        PdfFormWidget widget = Assert.Single(Assert.Single(PdfInspector.Inspect(Build(270).ToBytes()).FormFields).Widgets);
        Assert.Equal(20D, widget.Width, 3);
        Assert.Equal(80D, widget.Height, 3);
        Assert.Contains("form field", Assert.Throws<NotSupportedException>(() => Build(30).ToBytes()).Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ShrinkToFitUsesTheRemainingSpaceThenTheNextPageThenReportsTheContent() {
        PdfLayoutRegion Place(double minimumScale) {
            var capture = new PdfLayoutPositionCapture();
            byte[] bytes = Create(content => content
                .Rectangle(Points(60), Points(60), OfficeColor.Black)
                .Flow(flow => flow.Element(element => element.ShrinkToFit(minimumScale)
                    .Content(box => box.Rectangle(Points(150), Points(150), OfficeColor.Black))), capture: capture));
            Assert.Equal(capture.Last!.PageNumber, PdfInspector.Inspect(bytes).PageCount);
            return capture.Last!;
        }

        PdfLayoutRegion shrunk = Place(0.3D);
        Assert.Equal(1, shrunk.PageNumber);
        Assert.InRange(shrunk.Height.ToPoints(), 45D, 100D);
        PdfLayoutRegion moved = Place(0.9D);
        Assert.Equal(2, moved.PageNumber);
        Assert.InRange(moved.Height.ToPoints(), 149D, 160D);

        var tooLarge = Assert.Throws<ArgumentException>(() => Create(content => content
            .Element(element => element.ShrinkToFit(0.9D).Content(box => box.Rectangle(Points(150), Points(400), OfficeColor.Black)))));
        Assert.Contains("fit", tooLarge.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void RepeatingHeaderCanShowContentOnceOrSkipItsFirstPage() {
        byte[] bytes = PdfDocument.Create(document => document.Page(page => page
            .Header(header => header.Content(content => content
                .Flow(flow => flow.Paragraph("Letterhead"), Occurs(PdfFlowOccurrence.ShowOnce))
                .Flow(flow => flow.Paragraph("Running title"), Occurs(PdfFlowOccurrence.SkipOnce)), Points(4), Points(4)))
            .Content(content => content.Paragraph(LongText))), Options()).ToBytes();

        string[] pages = PageTexts(bytes);
        Assert.True(pages.Length > 2);
        Assert.Contains("Letterhead", pages[0], StringComparison.Ordinal);
        Assert.DoesNotContain("Running title", pages[0], StringComparison.Ordinal);
        Assert.All(pages.Skip(1), text => {
            Assert.DoesNotContain("Letterhead", text, StringComparison.Ordinal);
            Assert.Contains("Running title", text, StringComparison.Ordinal);
        });
    }

    [Theory]
    [InlineData("element")]
    [InlineData("row")]
    [InlineData("columns")]
    public void RepeatedContentStartsEveryFragmentAndIsTaggedOnce(string container) {
        void Body(PdfContentBuilder content) => content
            .Flow(flow => flow.Paragraph("Heading"), Occurs(PdfFlowOccurrence.Repeat)).Paragraph(LongText);
        byte[] bytes = Create(content => {
            if (container == "element") content.Element(element => element.Content(Body));
            else if (container == "row") content.Row(row => row.RelativeColumn(Body).RelativeColumn(column => column.Paragraph("Side")));
            else content.Columns(columns => columns.Element(element => element.Content(Body)));
        });

        string[] pages = PageTexts(bytes);
        Assert.True(pages.Length > 1);
        Assert.All(pages, text => Assert.Contains("Heading", text, StringComparison.Ordinal));
        Assert.Single(Enumerable.Range(1, pages.Length).SelectMany(page => ReadTaggedText(bytes, page)), text => text == "Heading");
    }

    [Fact]
    public void FlowThatCanNeverFitEndsInAMessageOrOnTheNextPage() {
        Assert.Throws<InvalidOperationException>(() => Create(content => content.Element(element => element.Content(box => box
            .Flow(flow => flow.Rectangle(Points(20), Points(151), OfficeColor.Black), Occurs(PdfFlowOccurrence.Repeat)).Paragraph(LongText)))));
        // Nothing follows repeated content at the top level of the document, so it has no place to repeat in.
        Assert.Throws<InvalidOperationException>(() => Create(content => content.Flow(flow => flow.Paragraph("x"), Occurs(PdfFlowOccurrence.Repeat))));

        byte[] bytes = Create(content => content.Paragraph("First")
            .Flow(flow => flow.Paragraph("Second"), new PdfFlowOptions { MinimumRemainingHeight = Points(100000) }));
        Assert.Equal(2, PdfInspector.Inspect(bytes).PageCount);
    }

    [Fact]
    public void RightToLeftRowsColumnsAndListsMirrorButKeepReadingOrder() {
        byte[] bytes = CreateRightToLeft(content => content
            .Row(row => row.RelativeColumn(column => column.Paragraph("First")).RelativeColumn(column => column.Paragraph("Second")))
            .NumberedList(new[] { "Item" })
            .Element(element => element.ContentDirection(OfficeTextDirection.LeftToRight).Content(box => box
                .Row(row => row.RelativeColumn(column => column.Paragraph("Left")).RelativeColumn(column => column.Paragraph("Right"))))));

        Assert.True(FindText(bytes, 1, "First").X > FindText(bytes, 1, "Second").X);
        PdfTextSpan item = FindText(bytes, 1, "Item");
        Assert.True(FindText(bytes, 1, "1").X >= item.X + item.Advance);
        Assert.True(FindText(bytes, 1, "Left").X < FindText(bytes, 1, "Right").X);
        string[] tagged = ReadTaggedText(bytes, 1);
        Assert.Equal(new[] { "First", "Second" }, tagged.Take(2));
        Assert.Equal(new[] { "Item", "Left", "Right" }, tagged.Skip(3));

        byte[] columns = CreateRightToLeft(content => content.Columns(flow => flow.Paragraph("First").ColumnBreak().Paragraph("Second")));
        Assert.True(FindText(columns, 1, "First").X > FindText(columns, 1, "Second").X);
        Assert.Equal(new[] { "First", "Second" }, ReadTaggedText(columns, 1));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RightToLeftTableMirrorsCellsStylesAndSpansAcrossPages(bool deferred) {
        var style = new PdfTableStyle {
            HeaderRowCount = 1,
            RepeatHeaderRowCount = 1,
            ColumnWidths = new List<OfficeLength?> { Points(80), Points(50), Points(30) },
            CellAlignments = new Dictionary<(int Row, int Column), OfficeAlignment> { [(1, 1)] = OfficeAlignment.Center }
        };
        var rows = new List<PdfTableCell[]> { new[] { new PdfTableCell("HeadA"), new PdfTableCell("HeadB"), new PdfTableCell("C") } };
        rows.Add(new[] { new PdfTableCell("Tall", rowSpan: 2), new PdfTableCell("Wide", columnSpan: 2) });
        rows.Add(new[] { new PdfTableCell("b2"), new PdfTableCell("c2") });
        for (int row = 3; row < 20; row++) rows.Add(new[] { new PdfTableCell("a" + row), new PdfTableCell("b" + row), new PdfTableCell("c" + row) });

        byte[] bytes = CreateRightToLeft(content => {
            if (deferred) content.DeferredTable(() => rows, 7, style: style);
            else content.Table(rows, new PdfTableOptions { Style = style });
        });

        int pages = PdfInspector.Inspect(bytes).PageCount;
        Assert.True(pages > 1);
        for (int page = 1; page <= pages; page++) {
            // The 80 point wide first column ends at the right margin on every page.
            Assert.InRange(FindText(bytes, page, "HeadA").X, 100D, 180D);
            Assert.InRange(FindText(bytes, page, "HeadB").X, 50D, 100D);
        }
        Assert.InRange(FindText(bytes, 1, "Tall").X, 100D, 180D);
        PdfTextSpan wide = FindText(bytes, 1, "Wide");
        Assert.Equal(60D, wide.X + wide.Advance / 2D, 1);
        Assert.True(FindText(bytes, 1, "b2").X > FindText(bytes, 1, "c2").X);
        Assert.Equal(new[] { "HeadA", "HeadB", "C", "Tall", "Wide", "b2", "c2" }, ReadTaggedText(bytes, 1).Take(7));
    }

    [Fact]
    public void ConditionalRunningContentKeepsItsOccurrencesWhenOtherGroupsComeAndGo() {
        byte[] bytes = PdfDocument.Create(document => document.Page(page => page
            .Header(header => header.Content(context => content => {
                if (context.PageNumber > 1) content.Flow(flow => flow.Paragraph("Continued"), Occurs(PdfFlowOccurrence.ShowOnce));
                content.Flow(flow => flow.Paragraph("Letterhead"), Occurs(PdfFlowOccurrence.ShowOnce));
            }, Points(4), Points(4)))
            // Nothing else is in the footer, so its first page has no height at all.
            .Footer(footer => footer.Content(content => content
                .Flow(flow => flow.Paragraph("Running title"), Occurs(PdfFlowOccurrence.SkipOnce)), Points(4), Points(4)))
            .Content(content => content.Paragraph(LongText))), Options()).ToBytes();

        string[] pages = PageTexts(bytes);
        Assert.True(pages.Length > 2);
        int[] PagesWith(string text) => Enumerable.Range(1, pages.Length).Where(page => pages[page - 1].Contains(text, StringComparison.Ordinal)).ToArray();
        Assert.Equal(new[] { 1 }, PagesWith("Letterhead"));
        Assert.Equal(new[] { 2 }, PagesWith("Continued"));
        Assert.Equal(Enumerable.Range(2, pages.Length - 1), PagesWith("Running title"));
    }

    [Fact]
    public void RepeatedRowContentLeavesRoomForKeptContentAndEndsWithItsColumn() {
        byte[] bytes = Create(content => content.Row(row => row
            .RelativeColumn(column => column
                .Flow(flow => flow.Paragraph("Heading").Spacer(Points(60)), Occurs(PdfFlowOccurrence.Repeat))
                .Rectangle(Points(20), Points(60), OfficeColor.Black, style: new PdfDrawingStyle { KeepWithNext = true })
                .Rectangle(Points(20), Points(50), OfficeColor.Black)
                .Paragraph("End"))
            .RelativeColumn(column => column.Paragraph(LongText))));

        string[] pages = PageTexts(bytes);
        int last = Array.FindIndex(pages, text => text.Contains("End", StringComparison.Ordinal));
        Assert.InRange(last, 1, pages.Length - 2);
        Assert.Equal(Enumerable.Range(0, last + 1), Enumerable.Range(0, pages.Length).Where(page => pages[page].Contains("Heading", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TurnedContentOfFixedWidthUsesTheOnlyFrameThatFits(bool drawing) {
        // A 160 x 64 box on its corner is 158 points wide and high; the page has 160.
        var capture = new PdfLayoutPositionCapture();
        CreateDocument(content => content.Flow(flow => flow.Element(element => element.Rotate(45).MaxWidth(Points(200)).Content(box => {
            if (drawing) box.Drawing(new OfficeDrawing(160, 64).AddShape(OfficeShape.Rectangle(160, 64), 0, 0), style: new PdfDrawingStyle { ConstrainToContentWidth = false });
            else box.Rectangle(Points(160), Points(64), OfficeColor.Black);
        })), capture: capture)).ToBytes();

        Assert.Equal(1, capture.Last!.PageNumber);
        Assert.Equal(224D * Math.Sqrt(0.5D), capture.Last.Height.ToPoints(), 1);
    }

    [Fact]
    public void RadioButtonsOfOneFieldKeepTheirOwnTurn() {
        byte[] bytes = PdfDocument.Create(document => document.Page(page => page
            .Canvas(canvas => canvas.RadioButton("choice", "Upright", true, Points(120), Points(120), Points(30), Points(14)))
            .Content(content => content.Element(element => element.Rotate(90).Content(box => box.RadioButtonGroup("choice", new[] { "First", "Second" }))))), Options()).ToBytes();

        IReadOnlyList<PdfFormWidget> widgets = Assert.Single(PdfInspector.Inspect(bytes).FormFields).Widgets;
        Assert.Equal(new[] { 14D, 14D, 30D }, widgets.Select(widget => widget.Width).OrderBy(width => width));
        Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(PdfEncoding.Latin1GetString(bytes), @"/R (90|270)\b").Count);
    }

    [Fact]
    public void RightToLeftMergedCellsUseTheirFirstColumnAndIgnoreSettingsInsideThem() {
        var style = new PdfTableStyle {
            HeaderRowCount = 0,
            ColumnWidths = new List<OfficeLength?> { Points(80), Points(80) },
            Alignments = new[] { OfficeAlignment.End, OfficeAlignment.Start }
        };
        byte[] Render(OfficeAlignment? covered) {
            PdfTableStyle table = style.Clone();
            if (covered is { } alignment) table.CellAlignments = new Dictionary<(int Row, int Column), OfficeAlignment> { [(0, 1)] = alignment };
            return CreateRightToLeft(content => content.Table(new[] { new[] { new PdfTableCell("Merged", columnSpan: 2) }, new[] { new PdfTableCell("A"), new PdfTableCell("B") } },
                new PdfTableOptions { Style = table }));
        }

        Assert.InRange(FindText(Render(null), 1, "Merged").X, 20D, 40D);
        Assert.InRange(FindText(Render(OfficeAlignment.Center), 1, "Merged").X, 20D, 40D);

        Assert.ThrowsAny<ArgumentException>(() => style.Alignments = new[] { OfficeAlignment.Start, OfficeAlignment.Justify });
        Assert.InRange(FindText(Render(null), 1, "Merged").X, 20D, 40D);
    }

    [Fact]
    public void RightToLeftBoxesAndTypedTablesStartAtTheRightEdge() {
        byte[] bytes = CreateRightToLeft(content => content
            .Element(element => element.Scale(0.5).Content(box => box.Rectangle(Points(20), Points(20), OfficeColor.Black)
                .Element(inner => inner.MaxWidth(Points(60)).Content(text => text.Paragraph("Scaled")))))
            .Table(new[] { new { Name = "Typed" } }, new PdfTableOptions { Style = new PdfTableStyle { ColumnWidths = new List<OfficeLength?> { Points(40) } } }));

        Assert.InRange(FindText(bytes, 1, "Scaled").X, 140D, 180D);
        Assert.InRange(FindText(bytes, 1, "Typed").X, 140D, 180D);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ParagraphDirectionAndPageDefaultsDecideTheIndentWheneverTheyAreSet(bool insideCallback) {
        byte[] bytes = PdfDocument.Create(document => document.Page(page => {
            page.Header(header => header.Content(_ => content => content.Paragraph("Top"), Points(4), Points(4)));
            page.Content(content => {
                content.Paragraph("Body");
                PdfParagraph live = null!;
                content.Paragraph(paragraph => {
                    paragraph.AddText("Latin");
                    if (insideCallback) paragraph.BaseDirection = OfficeTextDirection.LeftToRight;
                    live = paragraph;
                });
                live.BaseDirection = OfficeTextDirection.LeftToRight;
            });
            page.DefaultParagraphStyle(new PdfParagraphStyle { IndentStart = Points(30) });
        }), Options(OfficeTextDirection.RightToLeft)).ToBytes();

        foreach (string text in new[] { "Top", "Body" }) {
            PdfTextSpan span = PdfReadDocument.Open(bytes).Pages[0].GetTextSpans(includeArtifactText: true).First(item => item.Text.Contains(text, StringComparison.Ordinal));
            Assert.Equal(150D, span.X + span.Advance, 1);
        }
        Assert.Equal(50D, FindText(bytes, 1, "Latin").X, 1);
    }

    [Fact]
    public void RightToLeftListMarkerFollowsItsCenteredItemIntoANarrowerColumn() {
        byte[] bytes = CreateRightToLeft(content => content.Columns(columns => columns
                .Rectangle(Points(20), Points(150), OfficeColor.Black)
                .NumberedList(new[] { "It" }, OfficeAlignment.Center),
            new PdfMultiColumnOptions {
                BalanceLastPage = false,
                ColumnDefinitions = new[] { new PdfFlowColumn(PdfColumnWidth.Relative(2)), new PdfFlowColumn(PdfColumnWidth.Relative(1)) }
            }));

        PdfTextSpan item = FindText(bytes, 1, "It");
        Assert.True(item.X < 70D, "The item continues in the second column.");
        Assert.InRange(FindText(bytes, 1, "1").X - item.X - item.Advance, 0D, 12D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedContentReportsEveryPlaceItIsPainted(bool rowColumn) {
        var capture = new PdfLayoutPositionCapture();
        byte[] bytes = Create(content => {
            if (rowColumn) content.Row(row => row.RelativeColumn(column => column.Flow(flow => flow.Paragraph("Heading"), Occurs(PdfFlowOccurrence.Repeat), capture: capture).Paragraph(LongText)));
            else content.Element(element => element.Content(box => box.Flow(flow => flow.Paragraph("Heading"), Occurs(PdfFlowOccurrence.Repeat), capture: capture).Paragraph(LongText)));
        });

        using UglyToad.PdfPig.PdfDocument painted = UglyToad.PdfPig.PdfDocument.Open(bytes);
        int pages = painted.NumberOfPages;
        Assert.True(pages > 1);
        Assert.Equal(Enumerable.Range(1, pages), capture.Regions.Select(region => region.PageNumber));
        Assert.All(capture.Regions, region => {
            double baseline = painted.GetPage(region.PageNumber).Letters.First(letter => letter.Value == "H").StartBaseLine.Y;
            Assert.InRange(baseline, region.Y.ToPoints(), region.Y.ToPoints() + region.Height.ToPoints());
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedLinksAndPicturesAreTaggedOnce(bool declaresPdfUa) {
        PdfCreateOptions options = Options();
        if (declaresPdfUa) options.PdfUaIdentification = new PdfUaIdentification(1);
        byte[] bytes = PdfDocument.Create(document => document.Content(content => content.Element(element => element.Content(box => box
            .Flow(flow => flow
                .Paragraph(paragraph => paragraph.AddHyperlink("Heading", "https://example.com/"))
                .Image(PdfPngTestImages.CreateRgbPng(2, 2), Points(10), Points(10), new PdfImageStyle { AltText = "Logo" }), Occurs(PdfFlowOccurrence.Repeat))
            .Paragraph(LongText)))), options).ToBytes();

        int pages = PageTexts(bytes).Length;
        Assert.True(pages > 1);
        Assert.Equal(Enumerable.Range(1, pages), PdfInspector.Inspect(bytes).LinkAnnotations.Select(link => link.PageNumber ?? 0));
        Assert.Single(Enumerable.Range(1, pages).SelectMany(page => ReadTaggedText(bytes, page)), text => text == "Heading");
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfDocument.Load(bytes).Reader.TaggedContent());
        Assert.Single(tagged.StructureElements, element => element.StructureType == "Figure");
        // PDF/UA does not allow a link outside the structure tree.
        Assert.Equal(declaresPdfUa ? pages : 1, tagged.StructureElements.Count(element => element.StructureType == "Link"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RightToLeftNumericColumnAlignsItsOwnHeader(bool mergedHeader) {
        PdfTableCell[] header = mergedHeader
            ? new[] { new PdfTableCell("Amount", columnSpan: 2), new PdfTableCell("Name") }
            : new[] { new PdfTableCell("Amount"), new PdfTableCell("Code"), new PdfTableCell("Name") };
        byte[] bytes = CreateRightToLeft(content => content.Table(new[] { header, new[] { new PdfTableCell("12345678"), new PdfTableCell("x"), new PdfTableCell("Widget") } },
            new PdfTableOptions { Style = new PdfTableStyle {
                HeaderRowCount = 1, RightAlignNumeric = true, ColumnWidths = new List<OfficeLength?> { Points(60), Points(40), Points(60) },
                Alignments = new[] { OfficeAlignment.Left, OfficeAlignment.Left, OfficeAlignment.Left }
            } }));

        PdfTextSpan amount = FindText(bytes, 1, "Amount"), number = FindText(bytes, 1, "12345678");
        Assert.Equal(number.X + number.Advance, amount.X + amount.Advance, 1);
        Assert.Equal(FindText(bytes, 1, "Widget").X, FindText(bytes, 1, "Name").X, 1);
    }

    [Fact]
    public void ScaledFreeTextAnnotationKeepsItsProportions() {
        byte[] bytes = Create(content => content.Element(element => element.Scale(0.5).Content(box => box
            .FreeTextAnnotation("One line of text", Points(100), Points(24), fontSize: Points(12), padding: Points(4), borderColor: OfficeColor.Black, borderWidth: Points(2)))));

        string file = PdfEncoding.Latin1GetString(bytes);
        Assert.Contains("6 Tf", file, StringComparison.Ordinal);
        Assert.DoesNotContain("12 Tf", file, StringComparison.Ordinal);
    }

    [Fact]
    public void TurnedAndScaledContentIgnoresHiddenWidthsAndFitsAVeryNarrowFrame() {
        byte[] hidden = Create(content => content.Element(element => element.Rotate(90).Content(box => box
            .Flow(flow => flow.Rectangle(Points(300), Points(20), OfficeColor.Black), Occurs(PdfFlowOccurrence.SkipOnce)).Paragraph("Visible"))));
        Assert.Contains("Visible", PageTexts(hidden)[0], StringComparison.Ordinal);

        var capture = new PdfLayoutPositionCapture();
        Create(content => content.Flow(flow => flow.Element(element => element.Scale(0.5).MaxWidth(Points(1)).Content(box => box
            .Rectangle(Points(1), Points(20), OfficeColor.Black))), capture: capture));
        Assert.Equal(10D, Assert.Single(capture.Regions).Height.ToPoints(), 1);
    }

    [Fact]
    public void RepeatedContentInAScaledRowReportsItsPlaceOnThePage() {
        var capture = new PdfLayoutPositionCapture();
        Create(content => content.Element(element => element.Scale(0.5).Content(box => box.Row(row => row.RelativeColumn(column => column
            .Flow(flow => flow.Rectangle(Points(40), Points(30), OfficeColor.Black), Occurs(PdfFlowOccurrence.Repeat), capture: capture))))));

        Assert.Equal(15D, Assert.Single(capture.Regions).Height.ToPoints(), 1);
    }

    [Theory]
    [InlineData(OfficeTextDirection.LeftToRight)]
    [InlineData(OfficeTextDirection.RightToLeft)]
    public void TableUsesThePageDefaultStyleSetAfterItsContent(OfficeTextDirection direction) {
        byte[] bytes = PdfDocument.Create(document => document.Page(page => {
            page.Content(content => content.Table(new[] { new[] { "First", "Second" } }));
            page.DefaultTableStyle(new PdfTableStyle { HeaderRowCount = 0, Caption = "Late caption", ColumnWidths = new List<OfficeLength?> { Points(100), Points(50) } });
        }), Options(direction)).ToBytes();

        Assert.Contains("Late caption", PageTexts(bytes)[0], StringComparison.Ordinal);
        double first = FindText(bytes, 1, "First").X, second = FindText(bytes, 1, "Second").X;
        if (direction == OfficeTextDirection.LeftToRight) Assert.Equal(100D, second - first, 1);
        else Assert.True(first > second);
    }

    [Fact]
    public void RightToLeftPanelUsesThePageDefaultStyleSetAfterItsContent() {
        byte[] bytes = PdfDocument.Create(document => document.Page(page => {
            page.DefaultPanelStyle(new PdfPanelStyle { Padding = OfficeInsets.Uniform(Points(2)) });
            page.Content(content => content.Panel(panel => panel.Paragraph("Text")));
            page.DefaultPanelStyle(new PdfPanelStyle { MaxWidth = Points(80), Padding = OfficeInsets.Uniform(Points(10)) });
        }), Options(OfficeTextDirection.RightToLeft)).ToBytes();

        // The panel keeps to the right margin, and its text to the padding inside.
        PdfTextSpan text = FindText(bytes, 1, "Text");
        Assert.Equal(170D, text.X + text.Advance, 1);

        byte[] atTheEnd = PdfDocument.Create(document => document.Page(page => {
            page.Content(content => content.Panel(panel => panel.Paragraph("Text")));
            page.DefaultPanelStyle(new PdfPanelStyle { MaxWidth = Points(80), Alignment = OfficeAlignment.End, Padding = OfficeInsets.Uniform(Points(10)) });
        }), Options(OfficeTextDirection.RightToLeft)).ToBytes();
        text = FindText(atTheEnd, 1, "Text");
        Assert.Equal(90D, text.X + text.Advance, 1);
    }

    [Fact]
    public void TurnedHighlightsAndLinksKeepTheirCorners() {
        PdfDocument Build(double degrees, double nested = 0) => CreateDocument(content => content
            .Element(element => element.Rotate(degrees).Content(box => box.Element(inner => inner.Rotate(nested).Content(note => note
                .HighlightAnnotation("Note", Points(80), Points(10)).Paragraph(paragraph => paragraph.AddHyperlink("Link", "https://example.com/")))))));

        // Two eighth turns make a quarter turn, which the rectangle shows on its own.
        PdfAnnotation upright = Assert.Single(PdfInspector.Inspect(Build(45, 45).ToBytes()).Annotations, annotation => annotation.Subtype == "Highlight");
        Assert.Equal(10D, upright.Width, 2);
        Assert.Equal(80D, upright.Height, 2);

        byte[] bytes = Build(45).ToBytes();
        IReadOnlyList<PdfAnnotation> annotations = PdfInspector.Inspect(bytes).Annotations;
        PdfAnnotation highlight = Assert.Single(annotations, annotation => annotation.Subtype == "Highlight");
        IReadOnlyList<double> corners = highlight.QuadPoints;
        Assert.Equal(8, corners.Count);
        Assert.Equal(80D, Distance(corners, 0, 1), 1);
        Assert.Equal(10D, Distance(corners, 0, 2), 1);
        // Turned clockwise, the upper side runs down to the right at 45 degrees.
        Assert.Equal(corners[2] - corners[0], corners[1] - corners[3], 1);
        Assert.True(corners[2] > corners[0]);
        Assert.Equal(90D / Math.Sqrt(2D), highlight.Width, 1);

        PdfAnnotation link = Assert.Single(annotations, annotation => annotation.Subtype == "Link");
        Assert.Equal(link.QuadPoints[2] - link.QuadPoints[0], link.QuadPoints[1] - link.QuadPoints[3], 1);
        Assert.True(Distance(link.QuadPoints, 0, 2) < link.Height);

        // The appearance is painted from the corners, not as a filled box.
        string file = PdfTestContentText.ReadDecoded(bytes);
        int appearance = file.IndexOf("/OfficeIMOHighlightGs gs", StringComparison.Ordinal);
        Assert.DoesNotContain(" re f", file.Substring(appearance, file.IndexOf("Q\n", appearance, StringComparison.Ordinal) - appearance), StringComparison.Ordinal);
    }

    private static double Distance(IReadOnlyList<double> points, int from, int to) =>
        Math.Sqrt(Math.Pow(points[2 * to] - points[2 * from], 2) + Math.Pow(points[2 * to + 1] - points[2 * from + 1], 2));

    [Fact]
    public void RightToLeftImageUsesThePageDefaultStyleSetAfterItsContent() {
        byte[] bytes = PdfDocument.Create(document => document.Page(page => {
            page.Content(content => content
                .Image(PdfPngTestImages.CreateRgbPng(2, 2), Points(40), Points(10))
                .Image(PdfPngTestImages.CreateRgbPng(2, 2), Points(300), Points(30)));
            page.DefaultImageStyle(new PdfImageStyle { ScaleDownToFit = true, Alignment = OfficeAlignment.End });
        }), Options(OfficeTextDirection.RightToLeft)).ToBytes();

        PdfImagePlacement[] images = PdfImageExtractor.ExtractImagePlacements(bytes).OrderByDescending(image => image.Y).ToArray();
        Assert.Equal(new[] { 40D, 160D }, images.Select(image => Math.Round(image.Width, 1)));
        // The end of a right-to-left line is its left side.
        Assert.Equal(20D, images[0].X, 1);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TurnedElementTooTallForTheFirstPageHeaderMovesToALaterPage(bool sameHeaderEverywhere) {
        byte[] Render() => PdfDocument.Create(document => document.Page(page => page
            .Header(header => {
                if (sameHeaderEverywhere) header.Content(content => content.Spacer(Points(80)), Points(4), Points(4));
                else header.FirstPageContent(content => content.Spacer(Points(80)), Points(4), Points(4));
            })
            .Content(content => content.Element(element => element.Rotate(180).Content(box => box
                .Rectangle(Points(20), Points(100), OfficeColor.Black).Paragraph("Turned"))))), Options()).ToBytes();

        if (sameHeaderEverywhere) Assert.Contains("does not fit", Assert.Throws<ArgumentException>(Render).Message, StringComparison.Ordinal);
        else Assert.Equal(new[] { false, true }, PageTexts(Render()).Select(text => text.Contains("Turned", StringComparison.Ordinal)));
    }

    [Fact]
    public void CellAlignmentsChangedOneByOneSurviveTheStyleSnapshot() {
        var style = new PdfTableStyle {
            HeaderRowCount = 0,
            ColumnWidths = new List<OfficeLength?> { Points(160) },
            CellAlignments = new Dictionary<(int Row, int Column), OfficeAlignment> { [(0, 0)] = OfficeAlignment.Right }
        };
        style.SetCellAlignment(0, 0, null).SetCellAlignment(1, 0, OfficeAlignment.End);
        PdfTableCell[][] rows = { new[] { new PdfTableCell("One") }, new[] { new PdfTableCell("Two") } };

        byte[] leftToRight = Create(content => content.Table(rows, new PdfTableOptions { Style = style }));
        Assert.InRange(FindText(leftToRight, 1, "One").X, 20D, 40D);
        Assert.InRange(FindText(leftToRight, 1, "Two").X, 140D, 180D);
        byte[] rightToLeft = CreateRightToLeft(content => content.Table(rows, new PdfTableOptions { Style = style }));
        Assert.InRange(FindText(rightToLeft, 1, "One").X, 140D, 180D);
        Assert.InRange(FindText(rightToLeft, 1, "Two").X, 20D, 40D);
    }

    [Fact]
    public void TransformsAndDirectionRejectValuesTheyCannotLayOut() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { ContentDirection = OfficeTextDirection.TopToBottom });
        Assert.Throws<ArgumentOutOfRangeException>(() => Create(content => content.Element(element => element.Rotate(double.NaN))));
        Assert.Throws<ArgumentOutOfRangeException>(() => Create(content => content.Element(element => element.ShrinkToFit(0D))));
    }

    private static OfficeLength Points(double value) => OfficeLength.Points(value);

    [Theory]
    [InlineData(PdfComplianceProfile.PdfA1B, "1b")]
    [InlineData(PdfComplianceProfile.PdfA1A, "1a")]
    [InlineData(PdfComplianceProfile.PdfA2A, "2a")]
    public void TurnedAndRightToLeftPagesPassPdfA(PdfComplianceProfile profile, string flavour) {
        byte[] font = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
        byte[] bytes = PdfDocument.Create(document => document.Content(content => BuildStandardsContent(content, withLink: true)),
            Options(OfficeTextDirection.RightToLeft).PdfA(profile, "en-US")
                .EmbedStandardFont(PdfStandardFont.Helvetica, font, "Text").EmbedStandardFont(PdfStandardFont.HelveticaBold, font, "Text")).ToBytes();

        Assert.True(PageTexts(bytes).Length > 1);
        PdfExternalValidator validator = PdfExternalValidator.VeraPdf(flavour);
        if (!validator.IsAvailable) {
            PdfExternalValidator.SkipUnlessRequired(validator);
            return;
        }
        PdfExternalProcessResult result = validator.Run(bytes, "layout-controls-" + flavour + ".pdf");
        Assert.True(result.ExitCode == 0, result.GetDiagnosticText());
    }

    [Theory]
    [InlineData(PdfComplianceProfile.PdfX1A2003)]
    [InlineData(PdfComplianceProfile.PdfX3)]
    [InlineData(PdfComplianceProfile.PdfX4)]
    [InlineData(PdfComplianceProfile.PdfX6)]
    public void TurnedAndRightToLeftPagesPassThePdfXChecks(PdfComplianceProfile profile) {
        byte[] font = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
        byte[] bytes = PdfDocument.Create(document => document.Content(content => BuildStandardsContent(content, withLink: false)),
            Options(OfficeTextDirection.RightToLeft)
                .ConfigurePdfX(profile, IccMabTestProfiles.CreateCmykLab8Bidirectional(), "FOGRA39", PdfTrappingStatus.False)
                .EmbedStandardFont(PdfStandardFont.Helvetica, font, "Text").EmbedStandardFont(PdfStandardFont.HelveticaBold, font, "Text")).ToBytes();

        Assert.True(PageTexts(bytes).Length > 1);
        // Only the external PDF/X validator is missing here.
        Assert.All(PdfComplianceAnalyzer.AssessReadback(profile, bytes).Requirements.Where(requirement => requirement.Id != "pdfx-validation"),
            requirement => Assert.Equal(PdfComplianceRequirementStatus.Satisfied, requirement.Status));
    }

    private static void BuildStandardsContent(PdfContentBuilder content, bool withLink) {
        var raster = new OfficeRasterImage(4, 4);
        raster.SetPixel(1, 1, OfficeColor.FromRgba(200, 40, 60, 96));
        byte[] image = OfficePngWriter.Encode(raster);
        void Picture(PdfContentBuilder box) => box
            .Image(image, Points(30), Points(20), new PdfImageStyle { AltText = "Red mark" })
            .Rectangle(Points(20), Points(10), fillColor: OfficeColor.FromRgb(20, 40, 60), style: new PdfDrawingStyle { AltText = "Box" });

        content.Table(new[] { new[] { "First", "12" }, new[] { "Second", "3" } });
        content.Element(element => element.Rotate(90).Content(box => { box.Paragraph("Turned"); Picture(box); }));
        content.Element(element => element.Rotate(30).Scale(0.5).Content(box => {
            Picture(box);
            if (withLink) box.Paragraph(paragraph => paragraph.AddHyperlink("Turned link", "https://example.com/"));
        }));
        content.Element(element => element.Content(box => box
            .Flow(flow => {
                Picture(flow);
                if (withLink) flow.Paragraph(paragraph => paragraph.AddHyperlink("Heading", "https://example.com/"));
                else flow.Paragraph("Heading");
            }, Occurs(PdfFlowOccurrence.Repeat))
            .Paragraph(LongText)));
    }

    private static PdfFlowOptions Occurs(PdfFlowOccurrence occurrence) => new() { Occurrence = occurrence };

    private static PdfCreateOptions Options(OfficeTextDirection direction = OfficeTextDirection.Auto) => new() {
        TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers,
        ContentDirection = direction,
        PageSetup = {
            Size = new OfficePageSize(Points(200), Points(200)),
            Margins = { Left = Points(20), Top = Points(20), Right = Points(20), Bottom = Points(20) }
        }
    };

    private static PdfDocument CreateDocument(Action<PdfContentBuilder> build) =>
        PdfDocument.Create(document => document.Content(build), Options());

    private static byte[] Create(Action<PdfContentBuilder> build) => CreateDocument(build).ToBytes();

    private static byte[] CreateRightToLeft(Action<PdfContentBuilder> build) =>
        PdfDocument.Create(document => document.Content(build), Options(OfficeTextDirection.RightToLeft)).ToBytes();

    private static string[] PageTexts(byte[] bytes) =>
        PdfReadDocument.Open(bytes).Pages.Select(page => string.Join(" ", page.GetTextSpans(includeArtifactText: true).Select(span => span.Text))).ToArray();

    private static PdfTextSpan FindText(byte[] bytes, int page, string text) =>
        PdfReadDocument.Open(bytes).Pages[page - 1].GetTextSpans().First(span => span.Text.Contains(text, StringComparison.Ordinal));

    /// <summary>Text of the marked content on one page, in the order of the structure tree.</summary>
    private static string[] ReadTaggedText(byte[] bytes, int pageNumber) {
        PdfReadPage page = PdfReadDocument.Open(bytes).Pages[pageNumber - 1];
        Dictionary<int, string> text = page.GetTextSpans().Where(span => span.MarkedContentId.HasValue)
            .GroupBy(span => span.MarkedContentId!.Value).ToDictionary(group => group.Key, group => string.Concat(group.Select(span => span.Text)).Trim());
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfDocument.Load(bytes).Reader.TaggedContent());
        Dictionary<int, PdfStructureElementInfo> elements = tagged.StructureElements.ToDictionary(element => element.ObjectNumber);
        var result = new List<string>();
        foreach (int root in tagged.RootElementObjectNumbers) Visit(elements[root]);
        return result.ToArray();

        void Visit(PdfStructureElementInfo element) {
            foreach (PdfMarkedContentReference reference in element.MarkedContentReferences)
                if ((reference.PageObjectNumber ?? element.PageObjectNumber) == page.ObjectNumber && text.TryGetValue(reference.MarkedContentId, out string? value))
                    result.Add(value);
            foreach (int child in element.ChildElementObjectNumbers) if (elements.TryGetValue(child, out PdfStructureElementInfo? next)) Visit(next);
        }
    }
}
