using System.Globalization;

namespace OfficeIMO.Tests;

// Pictures and objects of the documents: inline, or anchored to a paragraph.
public sealed partial class WordPdfWordLayoutTests {
    private const double BoxHeight = 40D;

    private static string Emus(double points) => ((long)(points * 12700D)).ToString(CultureInfo.InvariantCulture);

    private static string Inline(double extent, string graphic, double width = 100D, double height = BoxHeight) =>
        $"<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/>" +
        $"<wp:effectExtent l=\"{Emus(extent)}\" t=\"{Emus(extent)}\" r=\"{Emus(extent)}\" b=\"{Emus(extent)}\"/><wp:docPr id=\"1\" name=\"Object\"/>{graphic}</wp:inline></w:drawing>";

    private static string InlinePicture(double extent) =>
        Inline(extent, "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"1\" name=\"Picture\"/><pic:cNvPicPr/></pic:nvPicPr>" +
            "<pic:blipFill><a:blip r:embed=\"{image}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>" +
            $"<a:ext cx=\"{Emus(100D)}\" cy=\"{Emus(BoxHeight)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>");

    private static string AnchoredPicture(double width, double height, double x, double y, string wrap, int behind, string horizontal = "margin") =>
        InlinePicture(0D)
            .Replace("<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">",
                $"<wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"{behind}\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>" +
                $"<wp:positionH relativeFrom=\"{horizontal}\"><wp:posOffset>{Emus(x)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{Emus(y)}</wp:posOffset></wp:positionV>")
            .Replace("</wp:inline>", "</wp:anchor>").Replace("<wp:docPr", wrap + "<wp:docPr")
            .Replace($"cx=\"{Emus(100D)}\" cy=\"{Emus(BoxHeight)}\"", $"cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"");
}
