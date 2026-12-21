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
}
