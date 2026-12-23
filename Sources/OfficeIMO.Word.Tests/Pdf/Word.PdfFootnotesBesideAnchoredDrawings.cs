using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // An anchored picture leaves the note area alone, so notes stay on the page that refers to them.
    [Fact]
    public void SaveAsPdf_FootnoteStaysOnItsPageBesideAnAnchoredPicture() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("BODY");
        paragraph.AddFootnote("NOTETEXT");
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
        document.AddParagraph("ANCHOR").AddImage(source, OfficeLength.Points(40D), OfficeLength.Points(40D), new WordImageOptions { FileName = "note.png", Wrapping = WordTextWrapping.InFrontOfText });
        document.AddParagraph().AddBreak(WordBreakType.Page);
        document.AddParagraph("SECOND");

        byte[] bytes = document.ToPdf().ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var note = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text.Contains("NOTETEXT")).BoundingBox;
        Assert.InRange(note.Bottom, 60D, 120D);
        Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.GetPlacements());
    }
}
