using System.IO.Packaging;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public class VisioShapeModelTests {
    private static readonly XNamespace V = "http://schemas.microsoft.com/office/visio/2012/main";

    [Fact]
    public void RotationIsClockwiseDegreesAndSavesVisioCounterclockwiseRadians() {
        string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
        VisioDocument document = VisioDocument.Create(filePath);
        VisioPage page = document.AddPage("Page-1");
        page.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Turned").Rotation = 30;
        document.Save();

        double angle = double.Parse(ReadShapeCell(filePath, "Angle"), System.Globalization.CultureInfo.InvariantCulture);
        Assert.Equal(-Math.PI / 6D, angle, 6);
        Assert.Equal(30D, VisioDocument.Load(filePath).Pages[0].Shapes[0].Rotation, 6);
    }

    [Fact]
    public void AddPlacesShapesFromTheTopLeftCorner() {
        VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
        VisioPage page = document.AddPage("Page-1", OfficeLength.Inches(8.5), OfficeLength.Inches(11));

        VisioShape shape = page.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(3), OfficeLength.Inches(1));

        Assert.Equal(2.5D, shape.PinX.ToInches(), 6);
        Assert.Equal(8.5D, shape.PinY.ToInches(), 6);
    }

    [Fact]
    public void UngroupKeepsChildrenWhereTheyAppearOnThePage() {
        VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
        VisioPage page = document.AddPage("Page-1");
        VisioShape left = page.AddRectangleAtPin(OfficeLength.Inches(2), OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1));
        VisioShape right = page.AddRectangleAtPin(OfficeLength.Inches(5), OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1));
        VisioShape group = page.GroupShapes(new[] { left, right });
        group.PinXInches += 1D;

        IReadOnlyList<VisioShape> promoted = group.Ungroup();

        Assert.Equal(new[] { left, right }, promoted);
        Assert.Equal(new[] { left, right }, page.Shapes);
        Assert.Equal(3D, left.PinX.ToInches(), 6);
        Assert.Equal(6D, right.PinX.ToInches(), 6);
        Assert.Equal(3D, right.PinY.ToInches(), 6);
    }

    [Fact]
    public void ConnectorArrowsAndDashStyleSaveAsNativeCodes() {
        string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
        VisioDocument document = VisioDocument.Create(filePath);
        VisioPage page = document.AddPage("Page-1");
        VisioShape start = page.AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1));
        VisioShape end = page.AddRectangle(OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1));
        page.AddConnector(start, end, new VisioConnectorOptions {
            StartArrow = OfficeLineMarkerKind.Diamond,
            EndArrow = OfficeLineMarkerKind.Triangle,
            StrokeDashStyle = OfficeStrokeDashStyle.Dash,
            Kind = OfficeConnectorKind.Elbow
        });
        document.Save();

        Assert.Equal("22", ReadConnectorCell(filePath, "BeginArrow"));
        Assert.Equal("13", ReadConnectorCell(filePath, "EndArrow"));
        VisioConnector loaded = VisioDocument.Load(filePath).Pages[0].Connectors[0];
        Assert.Equal(OfficeLineMarkerKind.Diamond, loaded.StartArrow);
        Assert.Equal(OfficeStrokeDashStyle.Dash, loaded.StrokeDashStyle);
        Assert.Equal(OfficeConnectorKind.Elbow, loaded.Kind);
        Assert.False(loaded.DynamicRouting);
    }

    private static string ReadShapeCell(string filePath, string cell) => ReadCell(filePath, cell, connector: false);

    private static string ReadConnectorCell(string filePath, string cell) => ReadCell(filePath, cell, connector: true);

    private static string ReadCell(string filePath, string cell, bool connector) {
        using Package package = Package.Open(filePath, FileMode.Open, FileAccess.Read);
        PackagePart part = package.GetPart(new Uri("/visio/pages/page1.xml", UriKind.Relative));
        using Stream stream = part.GetStream();
        XElement shape = XDocument.Load(stream).Descendants(V + "Shape")
            .Where(element => element.Elements(V + "Cell").Any(c => (string?)c.Attribute("N") == "BeginX") == connector)
            .First();
        return (string)shape.Elements(V + "Cell").First(c => (string?)c.Attribute("N") == cell).Attribute("V")!;
    }
}
