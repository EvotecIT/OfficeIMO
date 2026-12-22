using System.Xml.Linq;
using OfficeIMO.TestSupport;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public class VisioInheritedLineAndFillCells {
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/visio/2012/main";

    private static readonly string[] PaintCells = {
        "LineWeight", "LinePattern", "LineColor", "LineColorTrans", "FillPattern", "FillForegnd"
    };

    private static string Template(string fileName) =>
        Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", fileName);

    [Theory]
    [InlineData("DrawingWithShapes.vsdx")]
    [InlineData("DrawingWithJenkinsDiagram.vsdx")]
    [InlineData("VisioAdvancedRoadmap.vsdx")]
    public void SavingLoadedDrawingKeepsInheritedLineAndFillCellsInherited(string fileName) {
        byte[] original = File.ReadAllBytes(Template(fileName));

        byte[] saved = VisioDocument.Load(new MemoryStream(original)).ToBytes();

        List<string> gained = new();
        int masterBacked = 0;
        foreach (string part in PackageEntries.Names(original).Where(_ => _.StartsWith("visio/pages/page", StringComparison.Ordinal) && _.EndsWith(".xml", StringComparison.Ordinal))) {
            Dictionary<string, XElement> savedShapes = PackageEntries.ReadXml(saved, part).Descendants(Ns + "Shape")
                .ToDictionary(_ => (string)_.Attribute("ID")!);
            foreach (XElement shape in PackageEntries.ReadXml(original, part).Descendants(Ns + "Shape")) {
                if (shape.AncestorsAndSelf(Ns + "Shape").Any(_ => _.Attribute("Master") != null)) {
                    masterBacked++;
                }

                XElement savedShape = savedShapes[(string)shape.Attribute("ID")!];
                foreach (string cell in PaintCells) {
                    if (Cell(shape, cell) == null && Cell(savedShape, cell) != null) {
                        gained.Add($"{part} shape {shape.Attribute("ID")!.Value}: {cell}");
                    }
                }
            }
        }

        Assert.True(masterBacked > 0);
        Assert.Empty(gained);
    }

    [Fact]
    public void LineAndFillSetOnLoadedInstancesAreSaved() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioPage page = document.Pages[0];
        VisioShape rectangle = page.Shapes.Single(_ => _.Id == "1");
        Assert.NotNull(rectangle.Master);
        VisioConnector connector = page.Connectors[0];

        rectangle.FillColor = OfficeColor.FromRgb(0xC0, 0x00, 0x00);
        rectangle.StrokeColor = OfficeColor.FromRgb(0x00, 0x70, 0xC0);
        connector.StrokeColor = OfficeColor.FromRgb(0x00, 0xB0, 0x50);
        byte[] saved = document.ToBytes();

        XDocument xml = PackageEntries.ReadXml(saved, "visio/pages/page1.xml");
        XElement savedRectangle = xml.Descendants(Ns + "Shape").Single(_ => (string?)_.Attribute("ID") == "1");
        Assert.Equal("#C00000", (string?)Cell(savedRectangle, "FillForegnd")?.Attribute("V"));
        Assert.Equal("#0070C0", (string?)Cell(savedRectangle, "LineColor")?.Attribute("V"));
        // The cells left alone stay inherited.
        Assert.Null(Cell(savedRectangle, "FillPattern"));
        Assert.Null(Cell(savedRectangle, "LinePattern"));
        XElement savedConnector = xml.Descendants(Ns + "Shape").Single(_ => (string?)_.Attribute("ID") == connector.Id);
        Assert.Equal("#00B050", (string?)Cell(savedConnector, "LineColor")?.Attribute("V"));
        Assert.NotNull(Cell(savedConnector, "LineColorTrans"));

        VisioPage reloaded = VisioDocument.Load(new MemoryStream(saved)).Pages[0];
        Assert.Equal(OfficeColor.FromRgb(0xC0, 0x00, 0x00), reloaded.Shapes.Single(_ => _.Id == "1").FillColor);
        Assert.Equal(OfficeColor.FromRgb(0x00, 0xB0, 0x50), reloaded.Connectors.Single(_ => _.Id == connector.Id).StrokeColor);
    }

    [Fact]
    public void ShapesAddedToLoadedDrawingWriteTheirLineAndFillCells() {
        string template = Template("DrawingWithShapes.vsdx");
        HashSet<string> originalIds = new(PackageEntries.ReadXml(template, "visio/pages/page1.xml").Descendants(Ns + "Shape")
            .Select(_ => (string)_.Attribute("ID")!));
        VisioDocument document = VisioDocument.Load(template);
        VisioPage page = document.Pages[0];

        VisioShape plain = page.AddRectangle(OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1));
        VisioShape dropped = page.AddShape(document.GetMaster("Rectangle"), OfficeLength.Inches(5), OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1));
        page.AddConnector(plain, dropped);
        byte[] saved = document.ToBytes();

        List<XElement> added = PackageEntries.ReadXml(saved, "visio/pages/page1.xml").Root!.Element(Ns + "Shapes")!.Elements(Ns + "Shape")
            .Where(_ => !originalIds.Contains((string)_.Attribute("ID")!)).ToList();
        Assert.Equal(3, added.Count);
        Assert.Contains(added, _ => _.Attribute("Master") != null && Cell(_, "BeginX") == null);
        foreach (XElement shape in added) {
            foreach (string cell in new[] { "LineWeight", "LinePattern", "LineColor", "FillPattern", "FillForegnd" }) {
                Assert.NotNull(Cell(shape, cell));
            }
        }
    }

    [Fact]
    public void ClearingTheMasterKeepsTheLineAndFillTheShapeInherited() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioShape circle = document.Pages[0].Shapes.Single(_ => _.Id == "3");
        OfficeColor fill = circle.FillColor, stroke = circle.StrokeColor;
        circle.Master = null;

        VisioShape reloaded = VisioDocument.Load(new MemoryStream(document.ToBytes())).Pages[0].Shapes.Single(_ => _.Id == "3");

        Assert.Equal(fill, reloaded.FillColor);
        Assert.Equal(stroke, reloaded.StrokeColor);
    }

    [Fact]
    public void ReplacingTheMasterKeepsTheLineAndFillTheShapeInherited() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioPage page = document.Pages[0];
        VisioShape circle = page.Shapes.Single(_ => _.Id == "3");
        VisioMaster other = page.Shapes.First(_ => _.Master != null && _.Master != circle.Master && _.Children.Count == 0).Master!;
        OfficeColor fill = circle.FillColor, stroke = circle.StrokeColor;
        other.Shape.FillColor = OfficeColor.FromRgb(0xC0, 0x00, 0x00);
        page.ReplaceMaster(circle, other);

        byte[] saved = document.ToBytes();

        XElement written = PackageEntries.ReadXml(saved, "visio/pages/page1.xml").Descendants(Ns + "Shape").Single(_ => (string?)_.Attribute("ID") == "3");
        foreach (string cell in new[] { "LineWeight", "LinePattern", "LineColor", "FillPattern", "FillForegnd" }) Assert.NotNull(Cell(written, cell));
        VisioShape reloaded = VisioDocument.Load(new MemoryStream(saved)).Pages[0].Shapes.Single(_ => _.Id == "3");
        Assert.Equal(fill, reloaded.FillColor);
        Assert.Equal(stroke, reloaded.StrokeColor);
    }

    [Fact]
    public void ADuplicatedConnectorKeepsItsInheritedLineAndFill() {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        XDocument before = PackageEntries.ReadXml(document.ToBytes(), "visio/pages/page1.xml");
        VisioPage copy = document.DuplicatePage(document.Pages[0]);
        string id = copy.Connectors[0].Id;

        byte[] saved = document.ToBytes();

        XElement source = before.Descendants(Ns + "Shape").Single(_ => (string?)_.Attribute("ID") == document.Pages[0].Connectors[0].Id);
        string part = PackageEntries.Names(saved).Single(_ => _.StartsWith("visio/pages/page", StringComparison.Ordinal) && _.EndsWith("2.xml", StringComparison.Ordinal));
        XElement written = PackageEntries.ReadXml(saved, part).Descendants(Ns + "Shape").Single(_ => (string?)_.Attribute("ID") == id);
        Assert.Contains(PaintCells, cell => Cell(source, cell) == null);
        foreach (string cell in PaintCells) Assert.Equal((string?)Cell(source, cell)?.Attribute("V"), (string?)Cell(written, cell)?.Attribute("V"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ALoadedShapeRegisteredAsAMasterKeepsTheFillItInherited(bool asMaster) {
        VisioDocument document = VisioDocument.Load(Template("DrawingWithShapes.vsdx"));
        VisioShape circle = document.Pages[0].Shapes.Single(_ => _.Id == "3");
        OfficeColor fill = circle.FillColor;
        if (asMaster) document.RegisterMaster(new VisioMaster("registered", "Registered circle", circle));
        else document.RegisterMaster("Registered circle", circle);
        document.Pages[0].AddRectangle(OfficeLength.Inches(5), OfficeLength.Inches(3), circle.Width, circle.Height).Master = document.GetMaster("Registered circle");

        byte[] saved = document.ToBytes();

        XElement[] definitions = PackageEntries.Names(saved)
            .Where(_ => _.StartsWith("visio/masters/master", StringComparison.Ordinal) && _.EndsWith(".xml", StringComparison.Ordinal) && !_.EndsWith("masters.xml", StringComparison.Ordinal))
            .Select(_ => PackageEntries.ReadXml(saved, _).Descendants(Ns + "Shape").First()).ToArray();
        Assert.Contains(definitions, _ => string.Equals((string?)Cell(_, "FillForegnd")?.Attribute("V"), fill.ToVisioHex(), StringComparison.OrdinalIgnoreCase) && Cell(_, "LineWeight") != null);
        XElement instance = PackageEntries.ReadXml(saved, "visio/pages/page1.xml").Descendants(Ns + "Shape").Single(_ => (string?)_.Attribute("ID") == "3");
        Assert.Null(Cell(instance, "FillForegnd"));
    }

    private static XElement? Cell(XElement shape, string name) =>
        shape.Elements(Ns + "Cell").FirstOrDefault(_ => (string?)_.Attribute("N") == name);
}
