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
        using WordDocument vml = LoadNestedTableWithVmlPicture(inTextBox: false);

        var conversion = vml.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "native-nested-table-layout-approximated");
        byte[] bytes = conversion.ToBytes();
        var image = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.GetPlacements());
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        var left = Assert.Single(page.GetWords(), word => word.Text == "LEFT").BoundingBox;
        var right = Assert.Single(page.GetWords(), word => word.Text == "RIGHT").BoundingBox;
        // The picture run comes first, so the text follows it on the same line, inside the first cell.
        Assert.InRange(left.Left - (image.X + image.Width), -0.5D, 2D);
        Assert.True(image.X + image.Width < right.Left, "The picture stays in the first cell.");
        Assert.InRange(image.Y, left.Bottom - 6D, left.Top);
    }

    // Word writes pictures of embedded objects and of older documents this way: the frame is still a character of its line.
    [Theory]
    [InlineData("<w:pict>", "</w:pict>")]
    [InlineData("<w:object>", "</w:object>")]
    public void InlineVmlPictureInABodyParagraphStandsInItsLine(string open, string close) {
        using WordDocument vml = LoadBodyWithVmlPicture(open, close);
        byte[] bytes = vml.ToPdf().ToBytes();
        var image = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.GetPlacements());
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var left = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "LEFT").Letters[0];
        Assert.Equal(left.StartBaseLine.Y, image.Y, 0.1D);
        Assert.True(image.X > left.StartBaseLine.X, "The picture follows the text on its line.");
    }

    // An absolute position takes the picture out of its line, as an anchor does for a DrawingML picture.
    [Fact]
    public void FloatingVmlPictureStandsAtItsOffsetsFromTheParagraph() {
        using WordDocument vml = LoadBodyWithVmlPicture("<w:pict>", "</w:pict>",
            "position:absolute;margin-left:100pt;margin-top:60pt;z-index:251659264;");
        byte[] bytes = vml.ToPdf().ToBytes();
        var image = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.GetPlacements());
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var left = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "LEFT").Letters[0];
        Assert.Equal(left.StartBaseLine.X + 100D, image.X, 0.1D);
        Assert.InRange(left.StartBaseLine.Y - (image.Y + image.Height), 45D, 55D);
    }

    // A picture inside a text box in a cell is not part of the cell paragraph's own runs, so it keeps
    // the cell's picture fallback rather than being dropped.
    [Fact]
    public void VmlPictureInsideATextBoxInACellIsStillDrawn() {
        using WordDocument vml = LoadNestedTableWithVmlPicture(inTextBox: true);
        Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(vml.ToPdf().ToBytes()).Images.GetPlacements());
    }

    private static WordDocument LoadBodyWithVmlPicture(string open, string close, string position = "") {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("LEFT");
        using var picture = new MemoryStream(OfficeRasterImageEncoder.Encode(
            new OfficeRasterImage(4, 4, OfficeIMO.OfficeColor.Red), OfficeImageExportFormat.Png));
        paragraph.AddImage(picture, OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(40), new OfficeIMO.Word.WordImageOptions { FileName = "bar.png" });
        using var saved = new MemoryStream();
        document.Save(saved);
        return LoadWithVmlPicture(saved.ToArray(), id => open +
            "<v:shape id=\"bar\" o:spid=\"_x0000_i1025\" type=\"#_x0000_t75\" style=\"" + position + "width:12pt;height:40pt;visibility:visible;mso-width-percent:0;mso-width-percent:0\" " +
            "xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"><v:imagedata r:id=\"" + id + "\" o:title=\"\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/><o:lock v:ext=\"edit\" aspectratio=\"f\"/></v:shape>" + close);
    }

    private static WordDocument LoadNestedTableWithVmlPicture(bool inTextBox) {
        byte[] source;
        using (WordDocument document = WordDocument.Create()) {
            WordTable outer = document.AddTable(1, 1);
            WordTable inner = outer.Rows[0].Cells[0].AddTable(1, 2);
            WordParagraph paragraph = inner.Rows[0].Cells[0].Paragraphs[0];
            paragraph.AddText("LEFT");
            using var picture = new MemoryStream(OfficeRasterImageEncoder.Encode(
                new OfficeRasterImage(4, 4, OfficeIMO.OfficeColor.Red), OfficeImageExportFormat.Png));
            paragraph.AddImage(picture, OfficeIMO.OfficeLength.Points(12), OfficeIMO.OfficeLength.Points(10), new OfficeIMO.Word.WordImageOptions { FileName = "bar.png" });
            inner.Rows[0].Cells[1].Paragraphs[0].AddText("RIGHT");
            using var saved = new MemoryStream();
            document.Save(saved);
            source = saved.ToArray();
        }
        return LoadWithVmlPicture(source, id => {
            string picture = "<w:pict><v:shape id=\"bar\" type=\"#_x0000_t75\" style=\"width:12pt;height:10pt\" " +
                "xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:imagedata r:id=\"" + id + "\" " +
                "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/></v:shape></w:pict>";
            if (inTextBox) picture = "<w:pict><v:shape id=\"box\" style=\"width:60pt;height:30pt\" " +
                "xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:textbox><w:txbxContent><w:p><w:r>" + picture +
                "</w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>";
            return picture;
        });
    }

    private static WordDocument LoadWithVmlPicture(byte[] source, Func<string, string> createPicture) {
        var package = new MemoryStream();
        package.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string id = Regex.Match(xml, "r:embed=\"([^\"]+)\"").Groups[1].Value;
            xml = Regex.Replace(xml, "<w:drawing>.*?</w:drawing>", createPicture(id), RegexOptions.Singleline);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(xml);
        }
        package.Position = 0;
        return WordDocument.Load(package);
    }
}
