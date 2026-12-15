using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTableSignedIndentTests {
    [Theory]
    [InlineData("flow")]
    [InlineData("columns")]
    [InlineData("row")]
    public void SignedIndent_PreservesTableOriginAndColumnWidthsAcrossPageContinuation(string frame) {
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
            }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9)
        };
        var style = new PdfTableStyle {
            IndentStart = global::OfficeIMO.OfficeLength.Points(-12), MaxWidth = global::OfficeIMO.OfficeLength.Points(120), PreserveWidth = true,
            ColumnWidthWeights = new List<double> { 1, 1 }, HeaderRowCount = 0,
            MinimumBodyRowsOnFirstPage = 0, MinimumBodyRowsOnLastPage = 0,
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0), MinRowHeight = global::OfficeIMO.OfficeLength.Points(50), FontSize = global::OfficeIMO.OfficeLength.Points(9),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        string[][] rows = Enumerable.Range(1, 7).Select(index =>
            new[] { "Left" + index, "Right" + index }).ToArray();
        PdfDocument document = PdfDocument.Create(options);
        if (frame == "columns") {
            document.Columns(content => content.Table(rows, new PdfTableOptions { Style = style }),
                new PdfMultiColumnOptions { Gap = global::OfficeIMO.OfficeLength.Points(20), BalanceLastPage = false });
        } else if (frame == "row") {
            document.Compose(builder => builder.Page(page => page.Content(content =>
                content.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
        } else {
            document.Table(rows, style: style);
        }

        using var read = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        Assert.True(read.NumberOfPages >= 2);
        var words = Enumerable.Range(1, read.NumberOfPages).SelectMany(page => read.GetPage(page).GetWords()).ToArray();
        for (int index = 1; index <= 7; index++) {
            var left = Assert.Single(words, word => word.Text == "Left" + index);
            var right = Assert.Single(words, word => word.Text == "Right" + index);
            double[] origins = frame == "columns" ? new[] { 18D, 178D } : new[] { 18D };
            Assert.InRange(origins.Min(origin => Math.Abs(left.Letters[0].StartBaseLine.X - origin)), 0D, .03D);
            Assert.InRange(right.Letters[0].StartBaseLine.X - left.Letters[0].StartBaseLine.X, 59.97D, 60.03D);
            Assert.InRange(Math.Abs(right.Letters[0].StartBaseLine.Y - left.Letters[0].StartBaseLine.Y), 0D, .03D);
        }
    }
}
