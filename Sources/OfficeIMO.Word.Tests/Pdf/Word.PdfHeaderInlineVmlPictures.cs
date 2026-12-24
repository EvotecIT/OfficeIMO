using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Some producers write frame positions on an inline VML picture. They move nothing, so the picture takes its line
    // and the header keeps its layout.
    [Fact]
    public void SaveAsPdf_InlineVmlPictureWithFramePositionsKeepsTheHeaderLayout() {
        using WordDocument document = WordDocument.Create();
        WordParagraph heading = document.PageSetup.Header.AddParagraph("ABOVE");
        using var png = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeIMO.OfficeColor.Red), OfficeImageExportFormat.Png));
        heading.AddImage(png, OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(90), new OfficeIMO.Word.WordImageOptions { FileName = "logo.png" });
        heading.Edit(p => {
            W.Drawing drawing = p.Descendants<W.Drawing>().Single();
            string id = drawing.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Embed!;
            drawing.InsertBeforeSelf(new W.Break());
            drawing.Parent!.ReplaceChild(new W.Picture("<w:pict xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\" " +
                "xmlns:w10=\"urn:schemas-microsoft-com:office:word\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><v:shape type=\"#_x0000_t75\" stroked=\"f\" " +
                "style=\"width:160pt;height:90pt;margin-left:0pt;margin-top:0pt;mso-position-horizontal:left;mso-position-vertical:top;mso-position-horizontal-relative:char;mso-position-vertical-relative:line\">" +
                "<w10:wrap type=\"inline\"/><v:imagedata r:id=\"" + id + "\"/></v:shape></w:pict>"), drawing);
        });
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        var picture = Assert.Single(page.GetImages()).BoundingBox;
        Assert.Equal(160D, picture.Width, 1);
        Assert.InRange(picture.Top, words["BODY"], words["ABOVE"]);
        Assert.InRange(picture.Bottom, words["BODY"], words["ABOVE"] - 90D);
    }
}
