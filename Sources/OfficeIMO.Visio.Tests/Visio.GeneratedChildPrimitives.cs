using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class VisioGeneratedChildPrimitivesTests {
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";

    [Theory]
    [InlineData(true, "vsdx")]
    [InlineData(false, "vsdx")]
    [InlineData(true, "vdx")]
    [InlineData(false, "vdx")]
    public void GeneratedChildrenKeepTheirPrimitivesBeforeAndAfterSaving(bool deltasOnly, string format) {
        var document = VisioDocument.Create();
        document.WriteMasterDeltasOnly = deltasOnly;
        var master = document.RegisterMaster("Composite", Blueprint());
        VisioPage page = document.AddPage("Page", OfficeLength.Inches(8), OfficeLength.Inches(4));
        VisioShape instance = page.AddShapeAtPin("instance", master, OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)));
        // Instance labels cannot replace the geometry identity of their linked blueprints.
        instance.Children[0].NameU = "Custom oval label";
        instance.Children[1].NameU = "Custom decision label";
        instance.Children[2].Children[0].NameU = "Custom triangle label";
        AssertSilhouettes(page);

        VisioDocument reopened = Reopen(document, format);
        AssertSilhouettes(reopened.Pages[0]);
        VisioShape reopenedInstance = reopened.Pages[0].GetShape("instance")!;
        Assert.Equal("Composite", reopenedInstance.MasterNameU);
        Assert.Equal("Ellipse", reopenedInstance.Children[0].MasterShape!.NameU);
        Assert.Equal("Diamond", reopenedInstance.Children[1].MasterShape!.NameU);
        Assert.Equal("Triangle", reopenedInstance.Children[2].Children[0].MasterShape!.NameU);
    }

    [Fact]
    public void RootMasterKeepsItsRegisteredPrimitiveIdentity() {
        var document = VisioDocument.Create();
        var blueprint = new VisioShape("root", OfficeLength.Inches(1), OfficeLength.Inches(.5), OfficeLength.Inches(2), OfficeLength.Inches(1), "") {
            NameU = "Triangle", FillColor = OfficeColor.Blue, LinePattern = 0,
            TextStyle = new VisioTextStyle { FontSize = OfficeLength.Points(12) }
        };
        var master = document.RegisterMaster("Ellipse", blueprint);
        VisioPage page = document.AddPage("Page", OfficeLength.Inches(4), OfficeLength.Inches(4));
        VisioShape instance = page.AddShapeAtPin("instance", master, OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)));
        Assert.Same(blueprint, instance.MasterShape);
        Assert.Single(ShapeGroup(page, "instance").Elements(Svg + "ellipse"));
        foreach (VisioDocument saved in new[] { document, Reopen(document, "vsdx"), Reopen(document, "vdx") }) {
            OfficeRasterImage image = Raster(saved.Pages[0]);
            Assert.Equal(OfficeColor.Blue, image.GetPixel(255, 165));
            Assert.Equal(OfficeColor.White, image.GetPixel(105, 155));
        }
    }

    [Fact]
    public void RootStencilSemanticsDoNotReplaceReferencedChildPrimitives() {
        var stencil = new VisioStencilShape("flow.startend", "Start/End", "Ellipse", "Flowchart", OfficeLength.Inches(6), OfficeLength.Inches(2),
            tags: new[] { "Terminator" });
        var groupDocument = VisioDocument.Create();
        var groupMaster = groupDocument.RegisterMaster("Ellipse", Blueprint());
        groupMaster.StencilTags = new[] { "Terminator" };
        VisioPage groupPage = groupDocument.AddPage("Group", OfficeLength.Inches(8), OfficeLength.Inches(4));
        groupPage.AddShapeAtPin("instance", groupMaster, OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, groupPage.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, groupPage.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, groupPage.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, groupPage.DefaultUnit)));
        AssertSilhouettes(groupPage);

        var rootDocument = VisioDocument.Create();
        VisioPage rootPage = rootDocument.AddPage("Root", OfficeLength.Inches(8), OfficeLength.Inches(4));
        rootPage.AddStencilShapeAtPin(stencil, "root", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, rootPage.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, rootPage.DefaultUnit)));
        XElement root = ShapeGroup(rootPage, "root");
        Assert.Empty(root.Elements(Svg + "ellipse"));
        string outline = Assert.Single(root.Elements(Svg + "path")).Attribute("d")!.Value;
        Assert.StartsWith("M 200 300 L 600 300 C", outline, StringComparison.Ordinal);
        Assert.Contains("600 100 L 200 100 C", outline, StringComparison.Ordinal);
    }

    private static VisioShape Blueprint() {
        var root = new VisioShape("root", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(6), OfficeLength.Inches(2), "") { FillPattern = 0, LinePattern = 0 };
        root.ChildList.Add(Primitive("ellipse", "Ellipse", 1));
        root.ChildList.Add(Primitive("diamond", "Diamond", 3));
        var nested = new VisioShape("nested", OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(2), "") { FillPattern = 0, LinePattern = 0 };
        nested.ChildList.Add(Primitive("triangle", "Triangle", 1));
        root.ChildList.Add(nested);
        return root;
    }

    private static VisioShape Primitive(string id, string kind, double x) =>
        new(id, OfficeLength.Inches(x), OfficeLength.Inches(1), OfficeLength.Inches(1.5), OfficeLength.Inches(1), "") { NameU = kind, FillColor = OfficeColor.Blue, LinePattern = 0 };

    private static void AssertSilhouettes(VisioPage page) {
        XElement ellipse = ShapeGroup(page, "instance:ellipse");
        if (ellipse.Element(Svg + "ellipse") == null) {
            Assert.StartsWith("M 275 200 C", Assert.Single(ellipse.Elements(Svg + "path")).Attribute("d")!.Value,
                StringComparison.Ordinal);
        } else {
            Assert.Single(ellipse.Elements(Svg + "ellipse"));
        }
        Assert.Equal("M 400 250 L 475 200 L 400 150 L 325 200 Z",
            Assert.Single(ShapeGroup(page, "instance:diamond").Elements(Svg + "path")).Attribute("d")!.Value);
        Assert.Equal("M 525 250 L 600 150 L 675 250 Z",
            Assert.Single(ShapeGroup(page, "instance:triangle").Elements(Svg + "path")).Attribute("d")!.Value);
        Assert.Empty(ShapeGroup(page, "instance").Elements(Svg + "path"));
        Assert.Empty(ShapeGroup(page, "instance:nested").Elements(Svg + "path"));

        OfficeRasterImage image = Raster(page);
        Assert.Equal(OfficeColor.Blue, image.GetPixel(242, 165));
        Assert.Equal(OfficeColor.White, image.GetPixel(130, 155));
        Assert.Equal(OfficeColor.Blue, image.GetPixel(400, 200));
        Assert.Equal(OfficeColor.White, image.GetPixel(442, 165));
        Assert.Equal(OfficeColor.Blue, image.GetPixel(600, 200));
        Assert.Equal(OfficeColor.Blue, image.GetPixel(650, 240));
        Assert.Equal(OfficeColor.White, image.GetPixel(650, 160));
    }

    private static XElement ShapeGroup(VisioPage page, string id) => XDocument.Parse(page.ToSvgText(new VisioImageExportOptions {
        Scale = 100D / 96D, BackgroundColor = OfficeColor.Transparent,
        Content = VisioImageContent.All & ~(VisioImageContent.ShapeText | VisioImageContent.StencilArtwork)
    })).Descendants(Svg + "g").Single(g => (string?)g.Attribute("data-visio-shape-id") == id);

    private static OfficeRasterImage Raster(VisioPage page) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(page.ToImage(new VisioImageExportOptions {
            Scale = 100D / 96D, BackgroundColor = OfficeColor.White, Supersampling = 1,
            Content = VisioImageContent.All & ~(VisioImageContent.ShapeText | VisioImageContent.StencilArtwork)
        }).Bytes, out OfficeRasterImage? image));
        return image!;
    }

    private static VisioDocument Reopen(VisioDocument document, string format) => format == "vdx"
        ? VisioLegacyRoutes.LoadXml(new MemoryStream(document.ToVdx().Value)).Value
        : VisioDocument.Load(new MemoryStream(document.ToBytes()));
}
