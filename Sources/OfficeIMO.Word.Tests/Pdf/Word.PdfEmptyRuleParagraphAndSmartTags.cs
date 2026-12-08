using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_EmptyParagraphWithOnlyABottomBorderKeepsTheLineOfItsMark() {
        const string zeroSpacing = "<w:spacing w:before=\"0\" w:after=\"0\"/>";
        static string Body(string emptyParagraphBorder) =>
            "<w:p><w:pPr>" + zeroSpacing + "</w:pPr><w:r><w:t>RuleBefore</w:t></w:r></w:p>" +
            "<w:p><w:pPr>" + emptyParagraphBorder + zeroSpacing + "</w:pPr></w:p>" +
            "<w:p><w:pPr>" + zeroSpacing + "</w:pPr><w:r><w:t>RuleAfter</w:t></w:r></w:p>";

        double withRule = RenderEmptyParagraphGap(Body("<w:pBdr><w:bottom w:val=\"single\" w:sz=\"18\" w:space=\"1\" w:color=\"000000\"/></w:pBdr>"));
        double withoutRule = RenderEmptyParagraphGap(Body(string.Empty));

        // The empty line stays; the rule adds only its 1pt space and 2.25pt width below it.
        Assert.InRange(withRule - withoutRule, 2.5D, 4.5D);
    }

    private static double RenderEmptyParagraphGap(string body) {
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        double before = Assert.Single(words, word => word.Text == "RuleBefore").BoundingBox.Bottom;
        double after = Assert.Single(words, word => word.Text == "RuleAfter").BoundingBox.Bottom;
        return before - after;
    }

    [Fact]
    public void SaveAsPdf_DrawsTheTextOfNestedSmartTagsInParagraphsAndCells() {
        const string smartTag =
            "<w:smartTag w:uri=\"urn:schemas-microsoft-com:office:smarttags\" w:element=\"Street\">" +
            "<w:smartTagPr><w:attr w:name=\"kind\" w:val=\"street\"/></w:smartTagPr>" +
            "<w:smartTag w:uri=\"urn:schemas-microsoft-com:office:smarttags\" w:element=\"PlaceName\">" +
            "<w:r><w:t>TaggedStreet</w:t></w:r></w:smartTag></w:smartTag>";
        string body =
            "<w:p><w:r><w:t xml:space=\"preserve\">Office </w:t></w:r>" + smartTag + "</w:p>" +
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:p><w:r><w:t xml:space=\"preserve\">Cell </w:t></w:r>" + smartTag + "</w:p></w:tc></w:tr></w:tbl><w:p/>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        string text = string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Contains("Office TaggedStreet", text);
        Assert.Contains("Cell TaggedStreet", text);
        Assert.DoesNotContain("street", text);
    }
    [Fact]
    public void SaveAsPdf_EmptyRuleParagraphClosesTheBorderGroupOfTheParagraphAbove() {
        const string bottom = "<w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"000000\"/></w:pBdr>";
        string body =
            "<w:p><w:pPr>" + bottom + "</w:pPr><w:r><w:t>Title</w:t></w:r></w:p>" +
            "<w:p><w:pPr>" + bottom + "</w:pPr></w:p>" +
            "<w:p><w:r><w:t>After</w:t></w:r></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        var pdf = global::OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes()));
        byte[] png = pdf.Render.Pages(global::OfficeIMO.Pdf.PdfPageSelection.From(1), new global::OfficeIMO.Pdf.PdfPageRenderOptions { Dpi = 72 })[0].Bytes!;
        Assert.True(global::OfficeIMO.Drawing.OfficePngReader.TryDecode(png, out var page));
        byte[] pixels = page!.GetPixels();
        // Right of the short words only the rules are dark; count the separate dark bands down that column.
        int x = page.Width - 100, bands = 0;
        bool inBand = false;
        for (int y = 0; y < page.Height / 3; y++) {
            int offset = (y * page.Width + x) * 4;
            bool dark = pixels[offset] < 128 && pixels[offset + 1] < 128 && pixels[offset + 2] < 128;
            if (dark && !inBand) bands++;
            inBand = dark;
        }
        Assert.Equal(1, bands);
    }
}
