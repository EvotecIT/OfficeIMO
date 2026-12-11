using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public sealed class PdfTableCellVmlPictureTests {
    // An inline VML picture in a cell flows with the cell text, as an inline DrawingML picture does, so a
    // nested table holding one keeps its grid.
    [Fact]
    public void InlineVmlPictureInANestedTableCellFlowsWithItsText() {
        byte[] source;
        using (WordDocument document = WordDocument.Create()) {
            WordTable outer = document.AddTable(1, 1);
            WordTable inner = outer.Rows[0].Cells[0].AddTable(1, 2);
            WordParagraph paragraph = inner.Rows[0].Cells[0].Paragraphs[0];
            paragraph.AddText("LEFT");
            using var picture = new MemoryStream(OfficeRasterImageEncoder.Encode(
                new OfficeRasterImage(4, 4, OfficeIMO.OfficeColor.Red), OfficeImageExportFormat.Png));
            paragraph.AddImage(picture, "bar.png", OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(10));
            inner.Rows[0].Cells[1].Paragraphs[0].AddText("RIGHT");
            using var saved = new MemoryStream();
            document.Save(saved);
            source = saved.ToArray();
        }
        using var package = new MemoryStream();
        package.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string id = Regex.Match(xml, "r:embed=\"([^\"]+)\"").Groups[1].Value;
            xml = Regex.Replace(xml, "<w:drawing>.*?</w:drawing>",
                "<w:pict><v:shape id=\"bar\" type=\"#_x0000_t75\" style=\"width:12pt;height:10pt\" " +
                "xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:imagedata r:id=\"" + id + "\" " +
                "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/></v:shape></w:pict>",
                RegexOptions.Singleline);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(xml);
        }
        package.Position = 0;
        using WordDocument vml = WordDocument.Load(package);

        var conversion = vml.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-nested-table-layout-approximated");
        byte[] bytes = conversion.ToBytes();
        var image = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.Placements());
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        var left = Assert.Single(page.GetWords(), word => word.Text == "LEFT").BoundingBox;
        var right = Assert.Single(page.GetWords(), word => word.Text == "RIGHT").BoundingBox;
        // The picture run comes first, so the text follows it on the same line, inside the first cell.
        Assert.InRange(left.Left - (image.X + image.Width), -0.5D, 2D);
        Assert.True(image.X + image.Width < right.Left, "The picture stays in the first cell.");
        Assert.InRange(image.Y, left.Bottom - 6D, left.Top);
    }
}
