using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_RowBorderExceptionsReplaceTheTableBordersForTheirRow(bool rowException) {
        const string single = "w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"";
        const string none = "w:val=\"none\" w:sz=\"0\" w:space=\"0\" w:color=\"auto\"";
        string exception = rowException
            ? "<w:tblPrEx><w:tblBorders><w:top " + none + "/><w:left " + none + "/><w:bottom " + none + "/><w:right " + none +
              "/><w:insideH " + none + "/><w:insideV " + none + "/></w:tblBorders></w:tblPrEx>"
            : "";
        string body =
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/><w:tblBorders><w:top " + single + "/><w:left " + single + "/><w:bottom " + single +
            "/><w:right " + single + "/><w:insideH " + single + "/><w:insideV " + single + "/></w:tblBorders></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>" +
            "<w:tr>" + exception + "<w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        var c = Assert.Single(page.GetWords(), word => word.Text == "C").BoundingBox;
        // A vertical border beside the second row spans the height of its text.
        bool rowHasSideBorder = page.Paths.Any(path => path.GetBoundingRectangle() is { } box &&
            box.Width < 2D && box.Bottom <= c.Bottom && box.Top >= c.Top);
        Assert.Equal(!rowException, rowHasSideBorder);
    }
}
