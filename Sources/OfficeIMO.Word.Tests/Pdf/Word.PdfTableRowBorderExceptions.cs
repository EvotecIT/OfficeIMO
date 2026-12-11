using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A row's border exception replaces the table borders, or the configured fallback grid, for that row only.
    // Logical start and end sides count as left and right. Table borders declared as none stay off, even
    // where the fallback grid would draw a table that declares no borders.
    [Theory]
    [InlineData(null, "single")]
    [InlineData("top,left,bottom,right,insideH,insideV", "single")]
    [InlineData("start,end,insideV", "single")]
    [InlineData("left,right,insideV", null)]
    [InlineData("left,right,insideV", "none")]
    public void SaveAsPdf_RowBorderExceptionsReplaceTheTableBordersForTheirRow(string? exceptionSides, string? tableBorder) {
        const string single = "w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"";
        const string none = "w:val=\"none\" w:sz=\"0\" w:space=\"0\" w:color=\"auto\"";
        string exception = exceptionSides == null ? "" :
            "<w:tblPrEx><w:tblBorders>" + string.Concat(exceptionSides.Split(',').Select(side => "<w:" + side + " " + none + "/>")) +
            "</w:tblBorders></w:tblPrEx>";
        string declared = tableBorder == "none" ? none : single;
        string borders = tableBorder != null
            ? "<w:tblBorders><w:top " + declared + "/><w:left " + declared + "/><w:bottom " + declared + "/><w:right " + declared +
              "/><w:insideH " + declared + "/><w:insideV " + declared + "/></w:tblBorders>"
            : "";
        string body =
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/>" + borders + "</w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>" +
            "<w:tr>" + exception + "<w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>D</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { DefaultTableBorders = tableBorder != "single" }).ToBytes());
        var page = pdf.GetPage(1);
        // A vertical border beside a row spans the height of its text.
        bool HasSideBorder(string text) {
            var word = Assert.Single(page.GetWords(), candidate => candidate.Text == text).BoundingBox;
            return page.Paths.Any(path => path.GetBoundingRectangle() is { } box &&
                box.Width < 2D && box.Bottom <= word.Bottom && box.Top >= word.Top);
        }

        Assert.Equal(tableBorder != "none", HasSideBorder("A"));
        Assert.Equal(exceptionSides == null, HasSideBorder("C"));
    }
}
