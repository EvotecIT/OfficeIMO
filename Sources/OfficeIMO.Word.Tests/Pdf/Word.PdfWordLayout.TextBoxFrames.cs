using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Text boxes and the shapes beside them.
public sealed partial class WordPdfWordLayoutTests {
    // A connector beside a text box floats with it, so neither takes room from the body text.
    [Fact]
    public void SaveAsPdf_ConnectorBesideATextBoxLeavesTheTextInPlace() {
        static string Anchor(double x, double y, double width, double height, string shape) =>
            "<w:r><w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>" +
            $"<wp:positionH relativeFrom=\"column\"><wp:posOffset>{Emus(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{Emus(y)}</wp:posOffset></wp:positionV>" +
            $"<wp:extent cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"Shape\"/>" +
            $"<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp>{shape}</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
        static string Properties(double width, double height, string preset) =>
            $"<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/></a:xfrm><a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom>" +
            "<a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln></wps:spPr>";
        string box = Anchor(200D, 100D, 120D, 40D, "<wps:cNvSpPr txBox=\"1\"/>" + Properties(120D, 40D, "rect") +
            $"<wps:txbx><w:txbxContent>{Paragraph("BOX", 240)}</w:txbxContent></wps:txbx><wps:bodyPr/>");
        string connector = Anchor(260D, 140D, 0D, 60D, "<wps:cNvCnPr/>" + Properties(0D, 60D, "straightConnector1") + "<wps:bodyPr/>");
        using PdfPigDocument plain = Render(Paragraph("TOP", 240) + Paragraph("END", 240));
        using PdfPigDocument drawn = Render(Paragraph("TOP", 240).Replace("</w:p>", box + connector + "</w:p>") + Paragraph("END", 240));
        Assert.Equal(Baseline(plain, "END"), Baseline(drawn, "END"), 0.1D);
        // The box text starts past the left inset and half the outline.
        Assert.Equal(36D + 200D + 7.2D, Assert.Single(drawn.GetPage(1).GetWords(), word => word.Text == "BOX").BoundingBox.Left, 1.5D);
        Assert.InRange(Baseline(drawn, "TOP") - Baseline(drawn, "BOX"), 95D, 115D);
    }

    // An inline text box makes its line as tall as the box and starts at the paragraph's alignment.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_InlineTextBoxTakesTheRoomOfItsFrame(bool center) {
        const double width = 200D, height = 90D;
        string box = Inline(0D, "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/>" +
            $"<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>" +
            $"<wps:txbx><w:txbxContent>{Paragraph("BOX", 240)}</w:txbxContent></wps:txbx><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>", width, height);
        using PdfPigDocument plain = Render(Paragraph("TOP", 240) + Paragraph("END", 240));
        using PdfPigDocument drawn = Render(Paragraph("TOP", 240) + Paragraph(null, 240, box, center) + Paragraph("END", 240));
        Assert.Equal(height, Baseline(plain, "END") - Baseline(drawn, "END"), 0.1D);
        double left = 36D + 7.2D + (center ? (595.3D - 72D - width) / 2D : 0D);
        Assert.Equal(left, Assert.Single(drawn.GetPage(1).GetWords(), word => word.Text == "BOX").BoundingBox.Left, 1.5D);
    }
    // A group inside a group starts at its own origin, whose vertical part is left out when zero, and text keeps the default distance from its box.
    [Theory]
    [InlineData("-500", 50D)]
    [InlineData("NaN,", 0D)]
    public void SaveAsPdf_NestedVmlGroupKeepsItsOriginAndTextDistance(string origin, double left) {
        string cover = "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Cover Pages\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:group style=\"position:absolute;margin-left:0;margin-top:0;width:300pt;height:100pt\" coordsize=\"3000,1000\">" +
            "<v:group style=\"position:absolute;width:3000;height:1000\" coordorigin=\"" + origin + "\" coordsize=\"3000,1000\"><v:rect style=\"position:absolute;left:0;width:2000;height:500\" fillcolor=\"#FF0000\" stroked=\"f\">" +
            $"<v:textbox><w:txbxContent>{Paragraph("BOX", 240)}</w:txbxContent></v:textbox></v:rect></v:group></v:group></w:pict></w:r></w:p></w:sdtContent></w:sdt>";
        using PdfPigDocument pdf = Render(cover + Paragraph("BODY", 240));
        var box = Assert.Single(pdf.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle()), bounds => bounds is { Width: > 100D })!.Value;
        Assert.Equal(left, box.Left, 0.1D);
        Assert.Equal(box.Left + 7.2D, Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOX").Letters[0].StartBaseLine.X, 0.1D);
    }
}
