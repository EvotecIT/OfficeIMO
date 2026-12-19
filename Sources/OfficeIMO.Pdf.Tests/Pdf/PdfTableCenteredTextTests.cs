using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTableCenteredTextTests {
    private const double FontSize = 11D;
    private const double PageHeight = 220D;
    private const double Margin = 20D;

    /// <summary>The free space above and below centered text is equal, whatever the line height is.</summary>
    [Theory]
    [InlineData(1D, 40D, false, 1)]
    [InlineData(1.4D, 40D, false, 1)]
    [InlineData(2D, 40D, false, 1)]
    [InlineData(1.4D, 40D, true, 1)]
    [InlineData(2D, 40D, true, 1)]
    [InlineData(1.4D, 40D, false, 2)]
    [InlineData(2D, 40D, false, 2)]
    [InlineData(2D, 15D, false, 2)]
    [InlineData(1.4D, 0D, false, 1)]
    [InlineData(2D, 0D, false, 1)]
    public void CenteredTextHasEqualSpaceAboveAndBelow(double lineHeight, double rowHeight, bool canvas, int rowSpan) {
        PdfTableStyle style = CreateStyle(lineHeight, rowHeight, OfficeTextVerticalAlignment.Center, rowSpan);
        double measuredRow = rowHeight > 0D ? rowHeight * rowSpan : FontSize * lineHeight + 4D;
        var rows = rowSpan == 1
            ? new[] { new[] { PdfTableCell.TextCell("H") } }
            : new[] {
                new[] { PdfTableCell.Merge("H", rowSpan: 2), PdfTableCell.TextCell("") },
                new[] { PdfTableCell.TextCell("") }
            };

        double baseline = ReadBaseline(rows, style, canvas, measuredRow);

        double above = PageHeight - Margin - baseline - FontSize * .74D;
        double below = measuredRow - above - FontSize * .96D;
        Assert.Equal(below, above, 1);
    }

    [Theory]
    [InlineData(OfficeTextVerticalAlignment.Top, "H", 12D, true)]
    [InlineData(OfficeTextVerticalAlignment.Center, "H", 12D, true)]
    [InlineData(OfficeTextVerticalAlignment.Top, "H\nI", 26D, false)]
    [InlineData(OfficeTextVerticalAlignment.Center, "H\nI", 26D, false)]
    [InlineData(OfficeTextVerticalAlignment.Center, "H\nI", 30D, false)]
    public void TextTallerThanItsRowStaysAtTheTop(OfficeTextVerticalAlignment alignment, string text, double rowHeight, bool canvas) {
        PdfTableStyle style = CreateStyle(canvas ? 1.4D : 2D, rowHeight, alignment);

        double baseline = ReadBaseline(new[] { new[] { PdfTableCell.TextCell(text) } }, style, canvas, rowHeight);

        Assert.Equal(PageHeight - Margin - 2D - FontSize * .74D, baseline, 1);
    }

    /// <summary>Rows that keep partly visible lines show every line, so the text still has to fit to be centered.</summary>
    [Theory]
    [InlineData("H\nI", 26D, true)]
    [InlineData("H", 20D, false)]
    public void RowThatKeepsPartialLinesCentersOnlyTextThatFits(string text, double rowHeight, bool atTop) {
        PdfTableStyle style = CreateStyle(2D, rowHeight, OfficeTextVerticalAlignment.Center);
        style.PreservePartialCellLines = true;

        double baseline = ReadBaseline(new[] { new[] { PdfTableCell.TextCell(text) } }, style, canvas: false, rowHeight);

        double top = PageHeight - Margin - 2D - FontSize * .74D;
        if (atTop) Assert.Equal(top, baseline, 1);
        else Assert.True(baseline < top - 1D);
    }

    private static PdfTableStyle CreateStyle(double lineHeight, double rowHeight, OfficeTextVerticalAlignment alignment, int rowCount = 1) {
        var style = new PdfTableStyle {
            HeaderRowCount = 0,
            FontSize = OfficeLength.Points(FontSize),
            LineHeight = lineHeight,
            CellVerticalAlignments = new Dictionary<(int Row, int Column), OfficeTextVerticalAlignment> { [(0, 0)] = alignment },
            CellPaddingTop = OfficeLength.Points(2D),
            CellPaddingBottom = OfficeLength.Points(2D),
            SpacingBefore = OfficeLength.Points(0D)
        };
        if (rowHeight > 0D)
            style.FixedRowHeights = Enumerable.Repeat<OfficeLength?>(OfficeLength.Points(rowHeight), rowCount).ToArray();
        return style;
    }

    private static double ReadBaseline(PdfTableCell[][] rows, PdfTableStyle style, bool canvas, double height) {
        OfficeLength margin = OfficeLength.Points(Margin);
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(OfficeLength.Points(240D), OfficeLength.Points(PageHeight)),
                Margins = { Top = margin, Bottom = margin, Left = margin, Right = margin }
            }
        };
        PdfDocument document = PdfDocument.Create(options);
        // A row that cuts its text reports the loss.
        var save = new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report };
        byte[] bytes = canvas
            ? document.Canvas(c => c.Table(rows, margin, margin, OfficeLength.Points(100D), OfficeLength.Points(height), style)).ToBytes(save)
            : document.Table(rows, style: style).ToBytes(save);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        return Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == "H").StartBaseLine.Y;
    }
}
