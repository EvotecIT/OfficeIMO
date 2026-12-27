using System.IO;
using System.Linq;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Drawings made in Visio, whose shapes store only what differs from their master and theme.</summary>
public sealed class VisioThemedDrawingsTests {
    // The expected colors are the ones in the preview picture Visio saved in the same file.
    [Fact]
    public void ThemedShapesAndConnectorsLookAsInVisioAndKeepTheirThemeWhenSaved() {
        VisioDocument original = Load("DrawingWithShapes.vsdx");
        AssertLook(original);

        byte[] saved = original.ToBytes();
        AssertLook(VisioDocument.Load(new MemoryStream(saved)));
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(saved));
        using Stream page = archive.GetEntry("visio/pages/page1.xml")!.Open();
        Assert.DoesNotContain(XDocument.Load(page).Descendants().Where(cell => cell.Name.LocalName == "Cell"),
            cell => (string?)cell.Attribute("N") is "FillForegnd" or "LineColor" or "BeginArrow" or "EndArrow");

        static void AssertLook(VisioDocument document) {
            VisioPage page = document.Pages[0];
            VisioShape rectangle = page.Shapes.Single(shape => shape.NameU == "Rectangle");
            Assert.Equal(OfficeColor.Parse("#156082"), rectangle.FillColor);
            Assert.Equal(OfficeColor.Parse("#0E4A65"), rectangle.LineColor);
            Assert.Equal(new[] { OfficeColor.Parse("#A02B93"), OfficeColor.Parse("#156082") }, page.Connectors.Select(connector => connector.LineColor));
            Assert.All(page.Connectors, connector => {
                Assert.Equal(OfficeLineMarkerKind.Triangle, connector.EndArrow);
                Assert.NotEqual(OfficeLineMarkerKind.Triangle, connector.StartArrow);
                // Down from the first shape, then across to the second: the master holds the start and the row types.
                var route = VisioConnectorGeometry.GetPoints(connector);
                Assert.Equal(3, route.Count);
                Assert.Equal(route[0].X, route[1].X, 6);
                Assert.Equal(route[1].Y, route[2].Y, 6);
            });
            // PDF draws the same routes: two moves of the pen after the start, in the connector's color.
            foreach (VisioConnector connector in page.Connectors)
                Assert.Contains(document.ToDrawingsResult().Value[0].Shapes, item => item.Shape.StrokeColor == connector.LineColor
                    && item.Shape.PathCommands.Count == 3 && item.Shape.FillColor == null);
            XElement svg = XElement.Parse(page.ToSvgText());
            Assert.Contains(svg.DescendantsAndSelf(), text => text.Name.LocalName is "text" or "tspan" && text.Value == "This is diagram"
                && string.Equals((string?)text.Attribute("fill"), "#0E4A65", StringComparison.OrdinalIgnoreCase));
            var diagnostics = page.ToImage(new VisioImageExportOptions()).Diagnostics;
            Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == VisioNativeTextStyleResolver.DiagnosticCode);
        }
    }

    [Fact]
    public void ConnectorOutlineFollowsRowNumbersAndLeavesDeletedSectionsOut() {
        XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
        XElement Row(int index, string type, double x, double y) => new(ns + "Row", new XAttribute("T", type), new XAttribute("IX", index),
            new XElement(ns + "Cell", new XAttribute("N", "X"), new XAttribute("V", x)), new XElement(ns + "Cell", new XAttribute("N", "Y"), new XAttribute("V", y)));
        XElement Section(params XElement[] rows) => new(ns + "Section", new XAttribute("N", "Geometry"), new XAttribute("IX", 0), rows);
        var master = new VisioShape("master") { WidthInches = 2, HeightInches = 1 };
        master.PreservedGeometrySections.Add(Section(Row(1, "MoveTo", 0, 0), Row(3, "LineTo", 2, 0)));

        VisioShape Complete(XElement own) {
            var shape = new VisioShape("connector") { WidthInches = 2, HeightInches = 1 };
            foreach (XElement section in VisioShapeGeometry.CompleteSections(new[] { own }, master, new VisioInheritedGeometryBudget())!) shape.PreservedGeometrySections.Add(section);
            return shape;
        }

        Assert.True(VisioShapeGeometry.TryGetPreservedClosedPaths(Complete(Section(Row(2, "LineTo", 1, 1))), out var paths));
        Assert.Equal(new[] { 0D, 1D, 2D }, Assert.Single(paths).Points.Select(point => point.X));

        XElement deleted = Section(Row(1, "MoveTo", 0, 0), Row(3, "LineTo", 2, 0));
        deleted.SetAttributeValue("Del", "1");
        Assert.False(VisioShapeGeometry.TryGetPreservedClosedPaths(Complete(deleted), out _));
        Assert.False(VisioShapeGeometry.HasVisibleSectionLine(Complete(deleted)));

        VisioShape own = Complete(deleted);
        own.MasterShape = master;
        Assert.True(VisioShapeGeometry.TryGetRenderClosedPaths(own, new VisioInheritedGeometryBudget(), out var rendered));
        Assert.Empty(rendered);
    }

    [Theory]
    [InlineData(null, 128)]
    [InlineData("0.25", 191)]
    public void TransparencyComesFromTheThemeUnlessTheShapeHasItsOwn(string? own, int expectedAlpha) {
        using var file = new MemoryStream();
        byte[] template = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", "DrawingWithShapes.vsdx"));
        file.Write(template, 0, template.Length);
        using (var package = new System.IO.Compression.ZipArchive(file, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            Edit(package, "visio/theme/theme1.xml", theme => {
                foreach (XElement color in theme.Descendants().Where(item => item.Name.LocalName == "schemeClr" && item.Parent!.Name.LocalName == "solidFill" && (string?)item.Attribute("val") == "phClr"))
                    color.Add(new XElement(color.Name.Namespace + "alpha", new XAttribute("val", 50000)));
            });
            if (own != null) Edit(package, "visio/pages/page1.xml", page => {
                foreach (XElement shape in page.Descendants().Where(item => item.Name.LocalName == "Shape"))
                    shape.AddFirst(new XElement(shape.Name.Namespace + "Cell", new XAttribute("N", "FillForegndTrans"), new XAttribute("V", own)));
            });
        }
        file.Position = 0;

        VisioShape rectangle = VisioDocument.Load(file).Pages[0].Shapes.Single(shape => shape.NameU == "Rectangle");

        Assert.Equal(expectedAlpha, rectangle.FillColor.A);

        static void Edit(System.IO.Compression.ZipArchive package, string name, Action<XDocument> change) {
            using Stream part = package.GetEntry(name)!.Open();
            XDocument document = XDocument.Load(part);
            change(document);
            part.SetLength(0);
            document.Save(part);
        }
    }

    [Fact]
    public void ShapesOfAPageWithoutAThemeAreWhiteWithBlackLines() {
        VisioShape drop = Load("DrawingWithInfoAndShapes.vsdx").Pages[0].Shapes.Single(shape => shape.NameU == "Drop");

        Assert.Equal(OfficeColor.White, drop.FillColor);
        Assert.Equal(OfficeColor.Black, drop.LineColor);
        Assert.Equal(1, drop.LinePattern);
    }

    [Fact]
    public void OverlappingOutlinesOfAShapeLeaveAHole() {
        VisioPage page = Load("DrawingWithLotsOfShapresAndArrows.vsdx").Pages.Single(candidate => candidate.Name == "Page-3");
        VisioShape donut = page.Shapes.Single(shape => shape.NameU == "Donut");
        Assert.True(OfficeRasterImageDecoder.TryDecode(page.ToImage(new VisioImageExportOptions { Scale = 1D }).Bytes, out OfficeRasterImage? image));

        double scale = image!.Width / page.WidthInches;
        OfficeColor At(double offset) => image.GetPixel((int)((donut.PinXInches + offset) * scale), (int)((page.HeightInches - donut.PinYInches) * scale));
        Assert.Equal(OfficeColor.White, At(0));
        Assert.Equal(OfficeColor.Parse("#156082"), At(donut.WidthInches * 0.4));
    }

    [Fact]
    public void ChildrenOfAResizedGroupKeepTheSizesVisioLeftUnchanged() {
        VisioShape group = Load("DrawingWithJenkinsDiagram.vsdx").Pages[0].Shapes.Single(shape => shape.NameU == "Virtual Network");
        VisioShape icon = group.Children.Single(shape => shape.NameU == "Virtual Networks");

        Assert.True(group.WidthInches > 2 * group.MasterShape!.WidthInches);
        Assert.Equal(icon.MasterShape!.WidthInches, icon.WidthInches, 6);
        Assert.Equal(icon.MasterShape.HeightInches, icon.HeightInches, 6);
    }

    private static VisioDocument Load(string name) =>
        VisioDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Assets", "VisioTemplates", name));
}
