using System.IO.Compression;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A body text box draws its text at the top, in the middle or at the bottom of its frame, as its text anchor
    // says. Its paragraph, spacing included, sits in the free height of the 100pt frame accordingly.
    [Fact]
    public void SaveAsPdf_BodyTextBoxPlacesItsTextByItsVerticalAnchor() {
        double top = BoxLineTop("t"), middle = BoxLineTop("ctr"), bottom = BoxLineTop("b");
        Assert.InRange(bottom - top, 50D, 90D);
        Assert.Equal((bottom - top) / 2D, middle - top, 0.1D);
    }

    private static double BoxLineTop(string anchor) {
        byte[] source;
        using (WordDocument document = WordDocument.Create()) {
            WordParagraph paragraph = document.AddParagraph("BODYTEXT");
            WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXLINE", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
            box.RelativeWidthPercentage = 0;
            box.RelativeHeightPercentage = 0;
            box.Width = OfficeIMO.OfficeLength.Points(100D);
            box.Height = OfficeIMO.OfficeLength.Points(100D);
            box.AutoFit = WordTextBoxAutoFitType.NoAutoFit;
            using var saved = new MemoryStream();
            document.Save(saved);
            source = saved.ToArray();
        }
        var package = new MemoryStream();
        package.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            Assert.Contains("anchor=\"t\"", xml);
            xml = xml.Replace("anchor=\"t\"", "anchor=\"" + anchor + "\"");
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(xml);
        }
        package.Position = 0;
        using WordDocument loaded = WordDocument.Load(package);
        using PdfPigDocument pdf = PdfPigDocument.Open(loaded.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        return page.Height - Assert.Single(page.GetWords(), word => word.Text == "BOXLINE").BoundingBox.Top;
    }
}
