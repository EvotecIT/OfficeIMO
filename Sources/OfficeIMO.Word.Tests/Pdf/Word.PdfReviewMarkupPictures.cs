using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A picture in the line of the text stands for its line as text does.
    [Theory]
    [InlineData("paragraph", false)]
    [InlineData("paragraph", true)]
    [InlineData("mark", false)]
    [InlineData("mark", true)]
    public void SaveAsPdf_ChangeBarStandsBesideALineThatHoldsOnlyAPicture(string changed, bool cell) {
        const string revision = " w:id=\"5\" " + ReviewMarkupRevision + ">";
        using var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            using var picture = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            WordParagraph paragraph = cell ? source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : source.AddParagraph();
            paragraph.AddImage(picture, OfficeLength.Points(40D), OfficeLength.Points(30D), new WordImageOptions { FileName = "line.png" });
            source.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            int drawing = xml.IndexOf("<w:drawing", StringComparison.Ordinal);
            int run = xml.LastIndexOf("<w:r>", drawing, StringComparison.Ordinal), end = xml.IndexOf("</w:r>", drawing, StringComparison.Ordinal) + "</w:r>".Length;
            int start = xml.LastIndexOf("<w:p", run, StringComparison.Ordinal);
            while (xml[start + 4] is not (' ' or '>')) start = xml.LastIndexOf("<w:p", start - 1, StringComparison.Ordinal);
            const string text = "<w:r><w:t>Text</w:t></w:r>", lineBreak = "<w:r><w:br/></w:r>";
            string line = xml.Substring(run, end - run);
            ReplaceReviewMarkupEntry(archive, "word/document.xml", xml.Substring(0, start) + "<w:p><w:pPr>" + (changed == "paragraph"
                ? "<w:jc w:val=\"left\"/><w:pPrChange" + revision + "<w:pPr/></w:pPrChange></w:pPr>" + line + lineBreak + text
                : "<w:rPr><w:rPrChange" + revision + "<w:rPr/></w:rPrChange></w:rPr></w:pPr>" + text + lineBreak + line) + xml.Substring(xml.IndexOf("</w:p>", end, StringComparison.Ordinal)));
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        PdfRectangle bar = Assert.Single(ChangeBars(pdf.GetPage(1)));
        var drawn = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
        double middle = (drawn.Top + drawn.Bottom) / 2D, baseline = BalloonBaseline(pdf, "Text");
        Assert.InRange(middle, bar.Bottom, bar.Top);
        Assert.False(baseline > bar.Bottom && baseline < bar.Top);
    }

    [Theory]
    [InlineData("ins")]
    [InlineData("del")]
    public void SaveAsPdf_DrawsATrackedPictureInATableCell(string revision) {
        using var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            using var picture = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].AddImage(picture, OfficeLength.Points(40D), OfficeLength.Points(20D), new WordImageOptions { FileName = "tracked.png" });
            source.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            int start = xml.LastIndexOf("<w:r>", xml.IndexOf("<w:drawing", StringComparison.Ordinal), StringComparison.Ordinal);
            int end = xml.IndexOf("</w:r>", start, StringComparison.Ordinal) + "</w:r>".Length;
            ReplaceReviewMarkupEntry(archive, "word/document.xml",
                xml.Insert(end, "</w:" + revision + ">").Insert(start, "<w:" + revision + " w:id=\"5\" " + ReviewMarkupRevision + ">"));
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        var drawn = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
        Assert.Equal(40D, drawn.Width, 0.05D);
        Assert.Equal(20D, drawn.Height, 0.05D);
    }
}
