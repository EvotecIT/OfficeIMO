using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfAnchoredCanvasFlowTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BalancedParagraphContinuationEmitsItsAnchoredImageOnlyOnce(bool balanceLines) {
        byte[] image = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(12, 12, OfficeColor.Black), OfficeImageExportFormat.Png);
        var canvas = new PdfPageCanvas().ForegroundImage(image, 5, 5, 12, 12);
        var style = new PdfParagraphStyle { AnchoredCanvas = new PdfCanvasBlock(canvas.Items) };
        var document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
        }).Columns(content => content.Paragraph(paragraph => paragraph.AddText("ANCHOR " +
                string.Join(" ", Enumerable.Repeat("Column continuation text", 32))), style: style),
            new PdfMultiColumnOptions { ColumnCount = 2, Gap = global::OfficeIMO.OfficeLength.Points(12), BalanceLastPage = true, BalanceParagraphLines = balanceLines });
        for (int serialization = 0; serialization < 2; serialization++) {
            var reopened = PdfDocument.Load(document.ToBytes());
            var placement = Assert.Single(reopened.Images.GetPlacements());
            int anchorPage = Assert.Single(reopened.Reader.Pages(), page =>
                reopened.Reader.Text(OfficePageSelector.From(page.PageNumber)).Contains("ANCHOR")).PageNumber;
            Assert.Equal(anchorPage, placement.PageNumber);
            Assert.Equal(5, placement.X, 3);
            Assert.Equal(183, placement.Y, 3);
            Assert.Contains("continuation", reopened.Reader.Text(OfficePageSelector.From(reopened.Reader.Pages().Count)));
        }
    }

    // The rest of a cell is wrapped again for a narrower column, where a paragraph that had not begun still has its drawing.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CellRewrappedForTheNextColumnEmitsItsAnchoredImageOnce(bool anchoredLater) {
        byte[] image = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(12, 12, OfficeColor.Black), OfficeImageExportFormat.Png);
        var canvas = new PdfCanvasBlock(new PdfPageCanvas().ForegroundImage(image, 5, 5, 12, 12).Items);
        PdfTextRun[] first = { new(string.Join(" ", Enumerable.Repeat("Cell continuation text", 40))) }, last = { new("LAST") };
        PdfTableCell cell = new(first.Concat(last).ToArray(), new[] {
            new PdfTableCellParagraph(first) { AnchoredCanvas = anchoredLater ? null : canvas },
            new PdfTableCellParagraph(last) { AnchoredCanvas = anchoredLater ? canvas : null }
        });
        var document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(460), global::OfficeIMO.OfficeLength.Points(140)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12)
        }).Columns(content => content.Table(new[] { new[] { cell } }, new PdfTableOptions { Style = new PdfTableStyle { HeaderRowCount = 0 } }), new PdfMultiColumnOptions {
            ColumnDefinitions = new[] { new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(300)), global::OfficeIMO.OfficeLength.Points(20)), new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(100))) },
            BalanceLastPage = false
        });
        var reopened = PdfDocument.Load(document.ToBytes());
        int lastPage = Assert.Single(reopened.Reader.Pages(), page => reopened.Reader.Text(OfficePageSelector.From(page.PageNumber)).Contains("LAST")).PageNumber;
        Assert.True(lastPage > 1);
        Assert.Equal(anchoredLater ? lastPage : 1, Assert.Single(reopened.Images.GetPlacements()).PageNumber);
    }

    [Theory]
    [InlineData(1U, 2L, true)]
    [InlineData(3U, 2L, false)]
    public void ForegroundImagePaintsInZOrderWithAnInFrontOfTextCanvas(uint imageZOrder, long shapeZOrder, bool imageFirst) {
        byte[] image = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(12, 12, OfficeColor.Red), OfficeImageExportFormat.Png);
        OfficeShape shape = OfficeShape.Rectangle(40D, 40D);
        shape.FillColor = OfficeColor.Blue;
        var front = new PdfPageCanvas().Shape(shape, global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(5));
        var canvas = new PdfPageCanvas().ForegroundImage(image, 5, 5, 40, 40, zOrder: imageZOrder);
        canvas.AddItems(new PdfCanvasItem[] { new PdfCanvasInFrontOfTextItem(front.Items, shapeZOrder) });
        // A flow image on the page paints under both foreground layers.
        byte[] flow = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(10, 10, OfficeColor.Green), OfficeImageExportFormat.Png);
        var document = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Paragraph(paragraph => paragraph.AddText("Anchor"), style: new PdfParagraphStyle { AnchoredCanvas = new PdfCanvasBlock(canvas.Items) })
            .Image(flow, 30, 30);

        string content = System.Text.Encoding.ASCII.GetString(document.ToBytes());
        var draws = System.Text.RegularExpressions.Regex.Matches(content, @"/(\w+) Do").Cast<System.Text.RegularExpressions.Match>().ToList();
        Assert.Equal(2, draws.Count);
        int shapeAt = content.IndexOf("0 0 1 rg", StringComparison.Ordinal);
        Assert.True(shapeAt > 0);
        // The flow image is drawn first; the foreground picture is drawn before the shape only when it sits lower.
        Assert.Equal(imageFirst, draws[1].Index < shapeAt);
        Assert.True(draws[0].Index < shapeAt);
    }
}
