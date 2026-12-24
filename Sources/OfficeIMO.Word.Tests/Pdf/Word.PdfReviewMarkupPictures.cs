using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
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
