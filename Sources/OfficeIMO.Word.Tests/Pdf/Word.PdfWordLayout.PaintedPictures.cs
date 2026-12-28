using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Pictures of older documents, pictures in text boxes, and drawings of headers, footers and paragraphs that run over pages.
public sealed partial class WordPdfWordLayoutTests {
    // A picture of 20 by 30 points.
    private static string VmlPicture(string position = "", string crop = "", string parent = "pict") =>
        $"<w:{parent}><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"{position}width:20pt;height:30pt\"><v:imagedata r:id=\"{{image}}\" {crop}/></v:shape></w:{parent}>";

    private static string PictureFill(string shape, string color) =>
        shape.Replace($"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>", "<a:blipFill><a:blip r:embed=\"{image}\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>");

    private static PdfRectangle PictureBox(PdfPigDocument pdf, int page = 1) => Assert.Single(pdf.GetPage(page).GetImages()).BoundingBox;

    // The picture is painted twice as wide as its frame, which hides the half that is cropped.
    [Theory]
    [InlineData("")]
    [InlineData("position:absolute;margin-left:50pt;margin-top:10pt;")]
    public void SaveAsPdf_CropsAnOlderPicture(string position) {
        using PdfPigDocument pdf = Render(Paragraph("TEXT", 240, VmlPicture(position, "cropleft=\"32768f\"")));
        PdfRectangle picture = PictureBox(pdf);
        Assert.Equal(40D, picture.Width, 0.1D);
        Assert.Equal(Margin + (position.Length == 0 ? 0D : 50D) + 20D, picture.Right, 0.1D);
    }

    // The stored picture of an embedded object floats like any other older picture.
    [Theory]
    [InlineData("pict")]
    [InlineData("object")]
    public void SaveAsPdf_PlacesAnOlderPictureOfAHeaderAtItsPosition(string parent) {
        using PdfPigDocument pdf = Render(Paragraph("BODY", 240), Paragraph("HEAD", 240, VmlPicture("position:absolute;margin-left:300pt;margin-top:5pt;", parent: parent)));
        PdfRectangle picture = PictureBox(pdf);
        Assert.Equal(Margin + 300D, picture.Left, 0.1D);
        Assert.Equal(PageHeight - 25D, picture.Top, 0.1D);
    }
}
