using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A row that splits across pages continues under the repeated header row on the next page and finishes there.
    // Its merged first cell runs one line past the row, into the next row, so finishing the row breaks none of
    // that cell's paragraphs, and a page holding only the repeated header must not appear.
    [Theory]
    [InlineData(30)]
    [InlineData(40)]
    public void SaveAsPdf_SplitRowWithAMergedCellFinishesUnderTheRepeatedHeader(int linesBeforeTable) {
        const string pPr = "<w:pPr><w:widowControl/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>";
        static string Cell(string content, string properties = "") =>
            "<w:tc><w:tcPr><w:tcW w:w=\"1000\" w:type=\"dxa\"/>" + properties + "</w:tcPr>" + content + "</w:tc>";
        string Paragraph(string text) => "<w:p>" + pPr + "<w:r><w:t>" + text + "</w:t></w:r></w:p>";
        var body = new System.Text.StringBuilder();
        for (int line = 0; line < linesBeforeTable; line++) body.Append(Paragraph("F" + line));
        var merged = new System.Text.StringBuilder();
        for (int line = 0; line < 29; line++) merged.Append(Paragraph("M" + line));
        // The merged cell's last paragraph has two lines, the first beside the row's last line.
        merged.Append("<w:p>" + pPr + "<w:r><w:t>MX</w:t><w:br/><w:t>MY</w:t></w:r></w:p>");
        var other = new System.Text.StringBuilder();
        for (int line = 0; line < 30; line++) other.Append(Paragraph("B" + line));
        body.Append("<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid>");
        body.Append("<w:tr><w:trPr><w:tblHeader/></w:trPr>" + Cell(Paragraph("HEADA")) + Cell(Paragraph("HEADB")) + "</w:tr>");
        body.Append("<w:tr>" + Cell(merged.ToString(), "<w:vMerge w:val=\"restart\"/>") + Cell(other.ToString()) + "</w:tr>");
        body.Append("<w:tr>" + Cell(Paragraph(""), "<w:vMerge/>") + Cell(Paragraph("LAST")) + "</w:tr></w:tbl>");

        using WordDocument document = LoadReviewMarkupDocument(body.ToString());
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        var second = pdf.GetPage(2).GetWords();
        Assert.Contains(second, word => word.Text == "HEADA");
        Assert.Contains(second, word => word.Text == "B29");
        Assert.Contains(second, word => word.Text == "MY");
        Assert.Contains(second, word => word.Text == "LAST");
    }
}
