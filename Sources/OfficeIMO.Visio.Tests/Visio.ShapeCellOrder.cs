using System.Xml.Linq;
using OfficeIMO.TestSupport;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public class VisioShapeCellOrder {
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/visio/2012/main";

    // MS-VSDX orders a Shape's children as Cell*, Trigger*, Section*, Text?, Data1-3?, ForeignData?, Shapes?.
    [Theory]
    [InlineData("DrawingWithInfoAndShapes.vsdx")]
    [InlineData("DrawingWithJenkinsDiagram.vsdx")]
    [InlineData("DrawingWithLotsOfShapresAndArrows.vsdx")]
    [InlineData("DrawingWithShapes.vsdx")]
    [InlineData("DrawingWithSomeShapes.vsdx")]
    [InlineData("VisioAdvancedRoadmap.vsdx")]
    public void SavedShapesWriteTheirCellsFirst(string fileName) {
        byte[] original = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", fileName));

        byte[] saved = VisioDocument.Load(new MemoryStream(original)).ToBytes();

        List<string> outOfOrder = new();
        int shapes = 0;
        foreach (string part in PackageEntries.Names(saved).Where(_ => _.StartsWith("visio/pages/page", StringComparison.Ordinal) && _.EndsWith(".xml", StringComparison.Ordinal))) {
            foreach (XElement shape in PackageEntries.ReadXml(saved, part).Descendants(Ns + "Shape")) {
                shapes++;
                List<XElement> children = shape.Elements().ToList();
                int firstOther = children.FindIndex(_ => _.Name != Ns + "Cell");
                if (firstOther >= 0 && children.Skip(firstOther).Any(_ => _.Name == Ns + "Cell")) {
                    outOfOrder.Add($"{part} shape {shape.Attribute("ID")!.Value}");
                }
            }
        }

        Assert.True(shapes > 0);
        Assert.Empty(outOfOrder);
    }

    [Fact]
    public void AConnectorWithOnlyItsBeginningGetsEachEndpointCellOnce() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", "DrawingWithShapes.vsdx");
        VisioConnector connector = VisioDocument.Load(path).Pages[0].Connectors[0];
        byte[] source = PackageEntries.Rewrite(File.ReadAllBytes(path), "visio/pages/page1.xml", xml => {
            XDocument page = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);
            Shape(page, connector.Id).Elements(Ns + "Cell").Where(_ => (string?)_.Attribute("N") is "EndX" or "EndY").Remove();
            return page.ToString(SaveOptions.DisableFormatting);
        });

        XElement written = Shape(PackageEntries.ReadXml(VisioDocument.Load(new MemoryStream(source)).ToBytes(), "visio/pages/page1.xml"), connector.Id);

        foreach (string name in new[] { "BeginX", "BeginY", "EndX", "EndY" })
            Assert.Single(written.Elements(Ns + "Cell"), _ => (string?)_.Attribute("N") == name);
    }

    private static XElement Shape(XDocument page, string id) => page.Descendants(Ns + "Shape").Single(_ => (string?)_.Attribute("ID") == id);
}
