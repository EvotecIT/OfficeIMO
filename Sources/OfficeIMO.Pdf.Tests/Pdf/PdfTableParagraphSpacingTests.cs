using Xunit;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTableParagraphSpacingTests {
    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    [InlineData("canvas")]
    public void Fixed_rows_keep_a_fitting_text_line_when_trailing_paragraph_spacing_does_not_fit(string mode) {
        var first = new[] { PdfTextRun.Create("Visible") };
        var cells = new[] {
            new[] { new PdfTableCell(first, new[] { new PdfTableCellParagraph(first, spacingAfter: global::OfficeIMO.OfficeLength.Points(10)) }) },
            new[] { new PdfTableCell("Following") }
        };
        using var pdf = PdfPigDocument.Open(Render(mode, cells));
        var page = pdf.GetPage(1);
        Assert.Contains("Visible", page.Text);
        Assert.Contains("Following", page.Text);
        var firstGlyph = page.Letters.First(letter => letter.Value == "V");
        var nextGlyph = page.Letters.First(letter => letter.Value == "F");
        Assert.InRange(firstGlyph.StartBaseLine.Y - nextGlyph.StartBaseLine.Y, 15.9, 16.1);
    }

    [Theory]
    [InlineData("flow")]
    [InlineData("column")]
    public void Paragraph_gap_keeps_the_previous_line_visible_but_does_not_pull_the_next_line_into_a_fixed_row(string mode) {
        var first = new[] { PdfTextRun.Create("Visible") };
        var second = new[] { PdfTextRun.Create("Outside") };
        var paragraphs = new[] {
            new PdfTableCellParagraph(first, spacingAfter: global::OfficeIMO.OfficeLength.Points(8)),
            new PdfTableCellParagraph(second, spacingBefore: global::OfficeIMO.OfficeLength.Points(6))
        };
        var cells = new[] {
            new[] { new PdfTableCell(first.Concat(second), paragraphs) },
            new[] { new PdfTableCell("Following") }
        };
        using var pdf = PdfPigDocument.Open(Render(mode, cells));
        Assert.Contains("Visible", pdf.GetPage(1).Text);
        Assert.DoesNotContain("Outside", pdf.GetPage(1).Text);
        Assert.Contains("Following", pdf.GetPage(1).Text);
    }

    private static byte[] Render(string mode, PdfTableCell[][] cells) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(24), Bottom = global::OfficeIMO.OfficeLength.Points(24), Left = global::OfficeIMO.OfficeLength.Points(24), Right = global::OfficeIMO.OfficeLength.Points(24) }
        },
            DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        style.FontSize = global::OfficeIMO.OfficeLength.Points(10);
        style.LineHeight = 1.2;
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(16), global::OfficeIMO.OfficeLength.Points(16) };
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0);
        style.CellSpacing = global::OfficeIMO.OfficeLength.Points(0); style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0);
        return mode switch {
            "flow" => PdfDocument.Create(options).Table(cells, style: style).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }),
            "column" => PdfDocument.Create(options).Compose(compose => compose.Page(page => page.Content(content =>
                content.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style })))))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }),
            "canvas" => PdfDocument.Create(options).Canvas(canvas => canvas.Table(cells, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(192), global::OfficeIMO.OfficeLength.Points(32), style)).ToBytes(),
            _ => throw new ArgumentOutOfRangeException(nameof(mode))
        };
    }
}
