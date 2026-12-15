using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Theory]
    [InlineData("flow")]
    [InlineData("row")]
    [InlineData("columns")]
    [InlineData("canvas")]
    public void TablePairedBorders_OneSidedBoundaryReservesNeighbourText(string surface) {
        var style = MixedPairedBorderStyle();
        style.SetCellBorder(0, 0, MixedPairedBorder(right: true));
        byte[] bytes = RenderMixedPairedTable(surface, style);
        var lines = PairedBorderLines(bytes);
        using var pdf = PdfPigDocument.Open(bytes);
        var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "gypB");
        Assert.Equal(2, lines.Length);
        Assert.True(word.BoundingBox.Left >= lines.Max(line => line.X1) + 1,
            "The neighbour must reserve the incoming stroke even without its own border.");
        Assert.Null(style.CellPaddings);
        Assert.Single(style.CellBorders);
        Assert.Null(style.CellBorders[(0, 0)].RightBorder);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TablePairedBorders_DisabledOrNarrowerNeighbourStillReservesIncomingPaint(bool narrower) {
        var style = MixedPairedBorderStyle();
        style.SetCellBorder(0, 0, MixedPairedBorder(right: true));
        style.SetCellBorder(0, 1, new PdfCellBorder {
            Color = null, Top = false, Right = false, Bottom = false, Left = narrower,
            LeftBorder = new PdfCellBorderSide { Color = global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255), Width = global::OfficeIMO.OfficeLength.Points(.25) }
        });
        using var pdf = PdfPigDocument.Open(RenderMixedPairedTable("flow", style));
        var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "gypB");
        Assert.True(word.BoundingBox.Left >= 133);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(10)]
    public void TablePairedBorders_RowSpanReservesBothNeighboursWithCellSpacing(double spacing) {
        var style = MixedPairedBorderStyle();
        style.CellSpacing = global::OfficeIMO.OfficeLength.Points(spacing);
        style.SetCellBorder(0, 0, MixedPairedBorder(right: true));
        PdfTableCell[][] rows = {
            new[] { new PdfTableCell("gypA", rowSpan: 2), new PdfTableCell("gypB") },
            new[] { new PdfTableCell("gypD") }
        };
        byte[] bytes = RenderMixedPairedTable("flow", style, rows);
        var lines = PairedBorderLines(bytes);
        using var pdf = PdfPigDocument.Open(bytes);
        foreach (string marker in new[] { "gypB", "gypD" }) {
            var word = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == marker);
            Assert.True(word.BoundingBox.Left >= lines.Max(line => line.X1) + 1);
        }
    }

    [Theory]
    [InlineData("flow")]
    [InlineData("row")]
    [InlineData("columns")]
    [InlineData("canvas")]
    public void TablePairedBorders_LaterRowFillKeepsBothVisibleTracks(string surface) {
        var style = MixedPairedBorderStyle();
        style.SetCellBorder(0, 0, MixedPairedBorder(bottom: true));
        style.CellFills = new Dictionary<(int, int), global::OfficeIMO.OfficeColor> { [(1, 0)] = global::OfficeIMO.OfficeColor.FromRgb(255, 230, 160) };
        byte[] bytes = RenderMixedPairedTable(surface, style);
        var lines = PairedBorderLines(bytes);
        Assert.Equal(2, lines.Length);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(bytes));
        foreach (var line in lines) {
            int x = (int)Math.Round((line.X1 + line.X2) / 2);
            int y = (int)Math.Round(220 - line.Y1);
            Assert.Equal(OfficeColor.Red, raster.GetPixel(x, y));
        }
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2.5)]
    public void TablePairedBorders_SmallRadiusKeepsInnerTrackAlignedAndUnclipped(double radius) {
        var style = MixedPairedBorderStyle();
        style.CornerRadius = global::OfficeIMO.OfficeLength.Points(radius);
        style.PreferredWidth = global::OfficeIMO.OfficeLength.Points(300);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(20) };
        for (int column = 0; column < 3; column++) style.SetCellBorder(0, column, MixedPairedBorder(top: true));
        byte[] bytes = RenderMixedPairedTable("flow", style,
            new[] { new[] { new PdfTableCell("gypA"), new PdfTableCell("gypB"), new PdfTableCell("gypC") } });
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(bytes));
        for (int y = 27; y < 40; y++) {
            Assert.Equal(raster.GetPixel(180, y), raster.GetPixel(80, y));
            Assert.Equal(raster.GetPixel(180, y), raster.GetPixel(280, y));
        }
        Assert.Equal(OfficeColor.Red, raster.GetPixel(80, 34));
    }

    private static PdfCellBorder MixedPairedBorder(bool top = false, bool right = false, bool bottom = false) => new() {
        Color = global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0), Width = global::OfficeIMO.OfficeLength.Points(2), LineStyle = PdfCellBorderLineStyle.TwoLine,
        Top = top, Right = right, Bottom = bottom, Left = false
    };

    [Fact]
    public void TablePairedBorders_RoundedEdgeJoinsStraightNeighbourWithoutInteriorStubs() {
        var style = MixedPairedBorderStyle();
        style.CornerRadius = global::OfficeIMO.OfficeLength.Points(10);
        for (int row = 0; row < 2; row++)
            for (int column = 0; column < 2; column++) style.SetCellBorder(row, column, new PdfCellBorder {
                Color = global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0), Width = global::OfficeIMO.OfficeLength.Points(2), LineStyle = PdfCellBorderLineStyle.TwoLine
            });
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(RenderMixedPairedTable("flow", style)));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(126, 34));
        foreach (var border in style.CellBorders!.Values) { border.Left = false; border.Right = false; border.Bottom = false; }
        raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(RenderMixedPairedTable("flow", style)));
        Assert.NotEqual(OfficeColor.Red, raster.GetPixel(130, 40));
    }

    private static PdfTableStyle MixedPairedBorderStyle() => new() {
        HeaderRowCount = 0, BorderColor = null, HeaderFill = null, BandedRowFill = null,
        CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(12), LineHeight = 1, PreferredWidth = global::OfficeIMO.OfficeLength.Points(200),
        ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100) }, FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(20) },
        CellBorders = new Dictionary<(int, int), PdfCellBorder>()
    };

    private static byte[] RenderMixedPairedTable(string surface, PdfTableStyle style, PdfTableCell[][]? rows = null) {
        rows ??= new[] {
            new[] { new PdfTableCell("gypA"), new PdfTableCell("gypB") },
            new[] { new PdfTableCell("gypC"), new PdfTableCell("gypD") }
        };
        var document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(520), global::OfficeIMO.OfficeLength.Points(220)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            },
            CompressContentStreams = false
        });
        document.Compose(root => root.Page(page => page.Content(content => {
            switch (surface) {
                case "flow": content.Table(rows, new PdfTableOptions { Style = style }); break;
                case "row": content.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))); break;
                case "columns": content.Columns(inner => inner.Table(rows, new PdfTableOptions { Style = style }), new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false }); break;
                case "canvas": content.Canvas(canvas => canvas.Table(rows, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(40), style)); break;
                default: throw new ArgumentException("Unknown surface", nameof(surface));
            }
        })));
        return document.ToBytes();
    }
}
