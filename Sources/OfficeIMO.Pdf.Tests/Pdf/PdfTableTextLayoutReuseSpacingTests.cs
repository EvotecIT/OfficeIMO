using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTableTextLayoutReuseSpacingTests {
    [Theory]
    [InlineData(50D, 0D, false)]
    [InlineData(50D, 0D, true)]
    [InlineData(100D, 1D, false)]
    [InlineData(100D, 1D, true)]
    [InlineData(50D, 1D, false)]
    [InlineData(50D, 1D, true)]
    public void RepeatedCellTextPreservesEachRunsScalingAndSpacing(double scale, double spacing, bool styledFirst) {
        var natural = PdfTextRun.Create("ABCD");
        var styled = PdfTextRun.Create("ABCD").WithHorizontalTextScaling(scale).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(spacing));
        byte[] bytes = PdfDocument.Create(pdf => pdf.Content(content => content.Table(new[] {
            new[] { PdfTableCell.RichTextCell(new[] { styledFirst ? styled : natural }) },
            new[] { PdfTableCell.RichTextCell(new[] { styledFirst ? natural : styled }) }
        }, new PdfTableOptions { Style = new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12D),
            HeaderRowCount = 0,
            ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(200D) },
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D),
            CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0D)
        } })), new PdfCreateOptions { DefaultFont = PdfStandardFont.Courier, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D) }).ToBytes();

        using var document = PdfPigDocument.Open(bytes);
        var rows = document.GetPage(1).Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2))
            .OrderByDescending(row => row.Key)
            .ToArray();
        Assert.Equal(2, rows.Length);
        for (int index = 0; index < rows.Length; index++) {
            var letters = rows[index].OrderBy(letter => letter.StartBaseLine.X).ToArray();
            Assert.Equal("ABCD", string.Concat(letters.Select(letter => letter.Value)));
            bool isStyled = index == (styledFirst ? 0 : 1);
            double expectedAdvance = 3D * (7.2D * (isStyled ? scale / 100D : 1D) + (isStyled ? spacing : 0D));
            Assert.Equal(expectedAdvance, letters[3].StartBaseLine.X - letters[0].StartBaseLine.X, 3);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedCellTextKeepsEachRunsBaselineShift(bool raisedFirst) {
        var natural = PdfTextRun.Create("ABCD");
        var raised = PdfTextRun.Create("ABCD");
        raised.BaselineShift = 6D;
        byte[] bytes = PdfDocument.Create(pdf => pdf.Content(content => content.Table(new[] {
            new[] { PdfTableCell.RichTextCell(new[] { raisedFirst ? raised : natural }), PdfTableCell.RichTextCell(new[] { raisedFirst ? natural : raised }) }
        }, new PdfTableOptions { Style = new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12D),
            HeaderRowCount = 0,
            ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(100D) },
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0D),
            // Room above the text, so the raised glyphs stay inside the cell.
            CellPaddingTop = global::OfficeIMO.OfficeLength.Points(8D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(8D)
        } })), new PdfCreateOptions { DefaultFont = PdfStandardFont.Courier, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D) }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        // Without a diagnostics report, repeated cell text takes the shared layout path.
        using var document = PdfPigDocument.Open(bytes);
        var starts = document.GetPage(1).Letters.Where(letter => letter.Value == "A").OrderBy(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(2, starts.Length);
        double rise = starts[raisedFirst ? 0 : 1].StartBaseLine.Y - starts[raisedFirst ? 1 : 0].StartBaseLine.Y;
        Assert.Equal(6D, rise, 3);
    }
}
