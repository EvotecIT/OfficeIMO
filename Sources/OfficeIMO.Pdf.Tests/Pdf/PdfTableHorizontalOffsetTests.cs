using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTableHorizontalOffsetTests {
    [Theory]
    [InlineData("flow", OfficeAlignment.Left, -18)]
    [InlineData("flow", OfficeAlignment.Center, 12)]
    [InlineData("flow", OfficeAlignment.Right, -18)]
    [InlineData("columns", OfficeAlignment.Right, 12)]
    [InlineData("row", OfficeAlignment.Center, -18)]
    public void TranslationPreservesWidthsAndPagination(string frame, OfficeAlignment alignment, double offset) {
        using var baseline = PdfPigDocument.Open(Render(frame, alignment, 0));
        using var translated = PdfPigDocument.Open(Render(frame, alignment, offset));
        Assert.True(baseline.NumberOfPages >= 2);
        Assert.Equal(baseline.NumberOfPages, translated.NumberOfPages);
        for (int page = 1; page <= baseline.NumberOfPages; page++) {
            var original = baseline.GetPage(page).Letters;
            var moved = translated.GetPage(page).Letters;
            Assert.Equal(original.Count, moved.Count);
            for (int index = 0; index < original.Count; index++) {
                Assert.Equal(original[index].Value, moved[index].Value);
                Assert.InRange(Math.Abs(moved[index].StartBaseLine.X - original[index].StartBaseLine.X - offset), 0, .03);
                Assert.InRange(Math.Abs(moved[index].StartBaseLine.Y - original[index].StartBaseLine.Y), 0, .03);
            }
        }
    }

    [Fact]
    public void FloatingTranslationMovesTextReservationWithTheTable() {
        var style = new PdfTableStyle {
            HeaderRowCount = 0, MaxWidth = global::OfficeIMO.OfficeLength.Points(120), PreserveWidth = true,
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0), MinRowHeight = global::OfficeIMO.OfficeLength.Points(80),
            HorizontalOffset = global::OfficeIMO.OfficeLength.Points(30), Position = new PdfTablePosition()
        };
        using var read = PdfPigDocument.Open(PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400), global::OfficeIMO.OfficeLength.Points(300)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
            }
        }).Table(new[] { new[] { "floating" } }, style: style)
            .Paragraph(p => p.AddText("alongside")).ToBytes());
        var words = read.GetPage(1).GetWords().ToArray();
        var table = Assert.Single(words, word => word.Text == "floating");
        var alongside = Assert.Single(words, word => word.Text == "alongside");
        Assert.InRange(table.Letters[0].StartBaseLine.X, 69.97, 70.03);
        Assert.True(alongside.Letters[0].StartBaseLine.X >= 190);
    }

    private static byte[] Render(string frame, OfficeAlignment alignment, double offset) {
        var style = new PdfTableStyle {
            IndentStart = global::OfficeIMO.OfficeLength.Points(6), HorizontalOffset = global::OfficeIMO.OfficeLength.Points(offset), MaxWidth = global::OfficeIMO.OfficeLength.Points(120), PreserveWidth = true,
            ColumnWidthWeights = new List<double> { 1, 1 }, HeaderRowCount = 0,
            MinimumBodyRowsOnFirstPage = 0, MinimumBodyRowsOnLastPage = 0,
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0), MinRowHeight = global::OfficeIMO.OfficeLength.Points(50), FontSize = global::OfficeIMO.OfficeLength.Points(9),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        var document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
        });
        string[][] rows = Enumerable.Range(1, 7).Select(index => new[] { "Left" + index, "Right" + index }).ToArray();
        if (frame == "columns") document.Columns(content => content.Table(rows, new PdfTableOptions { Alignment = alignment, Style = style }),
            new PdfMultiColumnOptions { Gap = global::OfficeIMO.OfficeLength.Points(20), BalanceLastPage = false });
        else if (frame == "row") document.Compose(builder => builder.Page(page => page.Content(content =>
            content.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Alignment = alignment, Style = style }))))));
        else document.Table(rows, alignment, style);
        return document.ToBytes();
    }
}
