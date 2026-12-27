using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDeferredTableRowGroupingTests {
    [Theory]
    [InlineData("first")]
    [InlineData("last")]
    [InlineData("roles")]
    public void TableDeferred_MinimumBodyRowsPreservePaginationAcrossBatches(string mode) {
        using var expected = PdfPigDocument.Open(RenderMinimumBodyRows(mode, 20));
        using var actual = PdfPigDocument.Open(RenderMinimumBodyRows(mode, 1));
        Assert.Equal(expected.NumberOfPages, actual.NumberOfPages);
        for (int page = 1; page <= expected.NumberOfPages; page++) {
            var expectedWords = expected.GetPage(page).GetWords().ToArray();
            var actualWords = actual.GetPage(page).GetWords().ToArray();
            Assert.Equal(expectedWords.Length, actualWords.Length);
            for (int word = 0; word < expectedWords.Length; word++) {
                Assert.Equal(expectedWords[word].Text, actualWords[word].Text);
                Assert.Equal(expectedWords[word].BoundingBox.Left, actualWords[word].BoundingBox.Left, 3);
                Assert.Equal(expectedWords[word].BoundingBox.Top, actualWords[word].BoundingBox.Top, 3);
            }
        }
    }

    // A header cell set for one row stays with that row in a later part of the table.
    [Fact]
    public void RowsStyle_MovesHeaderScopesWithTheirRows() {
        var source = new PdfTableStyle {
            CellHeaderScopes = new Dictionary<(int Row, int Column), PdfCanvasTableHeaderScope> {
                [(1, 0)] = PdfCanvasTableHeaderScope.Column, [(3, 0)] = PdfCanvasTableHeaderScope.Row
            }
        };
        var moved = Assert.Single(DeferredTableBlock.CreateRowsStyle(source, new[] { 2, 3 }).CellHeaderScopes!);
        Assert.Equal((1, 0), moved.Key);
        Assert.Equal(PdfCanvasTableHeaderScope.Row, moved.Value);
    }

    private static byte[] RenderMinimumBodyRows(string mode, int batchSize) {
        bool roles = mode == "roles";
        var rows = new List<string[]>();
        if (roles) rows.Add(new[] { "Header" });
        rows.AddRange(Enumerable.Range(0, 7).Select(row => new[] { $"Body{row}" }));
        if (roles) rows.Add(new[] { "Footer" });
        var style = new PdfTableStyle {
            HeaderRowCount = roles ? 1 : 0, FooterRowCount = roles ? 1 : 0,
            HeaderFill = null, FooterFill = null, BorderColor = null, BandedRowFill = null,
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(12), LineHeight = 1,
            FixedRowHeights = (Enumerable.Repeat<double?>(20, rows.Count).ToList()) is { } lengths1984 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths1984, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null,
            ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100) }, PreferredWidth = global::OfficeIMO.OfficeLength.Points(100),
            MinimumBodyRowsOnFirstPage = mode == "last" ? 0 : 2,
            MinimumBodyRowsOnLastPage = mode == "first" ? 0 : 2
        };
        var document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(roles ? 160 : 120)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            }
        });
        document.Compose(root => root.Page(page => page.Content(content => {
            if (mode != "last") content.Paragraph(paragraph => paragraph.AddText("Preamble\nContinuation"),
                style: new PdfParagraphStyle { FontSize = global::OfficeIMO.OfficeLength.Points(12), LineHeight = 1, SpacingAfter = global::OfficeIMO.OfficeLength.Points(0) });
            content.DeferredTable(() => rows, batchSize, style: style);
        })));
        return document.ToBytes();
    }
}
