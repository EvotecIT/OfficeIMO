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
    public void TransformsAndDirectionRejectValuesTheyCannotLayOut() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { ContentDirection = OfficeTextDirection.TopToBottom });
        Assert.Throws<ArgumentOutOfRangeException>(() => Create(content => content.Element(element => element.Rotate(double.NaN))));
        Assert.Throws<ArgumentOutOfRangeException>(() => Create(content => content.Element(element => element.ShrinkToFit(0D))));
    }

    private static OfficeLength Points(double value) => OfficeLength.Points(value);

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
