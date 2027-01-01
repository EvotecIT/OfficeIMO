using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;

namespace OfficeIMO.TestSupport;

/// <summary>Puts a picture into a shape of a diagram the way Office does, in the diagram's data and not in its stored drawing.</summary>
internal static class DiagramPicture {
    internal static readonly OfficeColor Color = OfficeColor.FromRgb(0x00, 0xB0, 0x50);

    /// <summary>Fills the first box of the diagram with a picture of one colour.</summary>
    internal static void AddToFirstBox(DiagramDataPart part) {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main", dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        ImagePart image = part.AddNewPart<ImagePart>("image/png", "rIdPicture");
        using (var png = new MemoryStream(OfficePngWriter.Encode(new OfficeRasterImage(8, 8, Color)))) image.FeedData(png);
        XDocument data;
        using (Stream source = part.GetStream(FileMode.Open)) data = XDocument.Load(source);
        XElement properties = data.Descendants(dgm + "pt").First(point => (string?)point.Element(dgm + "prSet")?.Attribute("presStyleLbl") == "node1").Element(dgm + "spPr")!;
        properties.Add(new XElement(a + "blipFill", new XElement(a + "blip", new XAttribute(r + "embed", "rIdPicture")), new XElement(a + "stretch", new XElement(a + "fillRect"))));
        using Stream target = part.GetStream(FileMode.Create);
        data.Save(target);
    }
}
