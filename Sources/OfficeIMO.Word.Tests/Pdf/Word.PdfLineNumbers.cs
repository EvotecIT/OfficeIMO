using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("w:countBy=\"1\"", "1 2 3 4", "1 2", "1")]
    [InlineData("w:countBy=\"2\" w:start=\"4\" w:restart=\"continuous\"", "6 8", "10", "")]
    [InlineData("w:countBy=\"1\" w:restart=\"newSection\"", "1 2 3 4", "5 6", "1")]
    public void SaveAsPdf_NumbersBodyLinesByInterval_Start_AndRestart(string numbering, string first, string second, string third) {
        const string geometry = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        string section = geometry + "<w:lnNumType w:distance=\"360\" " + numbering + "/>";
        using WordDocument document = LoadReviewMarkupDocument(
            // An indented paragraph is numbered at the same place, a table and a suppressed paragraph are not counted, an empty paragraph is.
            "<w:p><w:pPr><w:ind w:left=\"720\"/></w:pPr><w:r><w:t>Alpha</w:t><w:br/><w:t>Beta</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:suppressLineNumbers/></w:pPr><w:r><w:t>Skipped</w:t></w:r></w:p>" +
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
            "<w:p/><w:p><w:pPr><w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\"/></w:pBdr></w:pPr><w:r><w:t>Gamma</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Delta</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:sectPr>" + section + "</w:sectPr></w:pPr><w:r><w:t>Epsilon</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>Zeta</w:t></w:r></w:p>",
            sectionXml: section);
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out _);
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        string[] pages = pdf.GetPages().Select(page => string.Join(" ", page.GetWords().Where(word => word.Text.All(char.IsDigit)).Select(word => {
            // Numbers end 18 points left of the text column and share the baseline of their line.
            Assert.InRange(word.BoundingBox.Right, 53D, 54.1D);
            return word.Text;
        }))).ToArray();
        Assert.Equal(new[] { first, second, third }, pages);
    }
}
