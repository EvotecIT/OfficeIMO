using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OpenMcdf;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Charts, diagrams, embedded files and ink keep their parts to themselves, as Office expects.</summary>
public sealed class PowerPointCopiedObjectsTests {
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string SlidePart = "/ppt/slides/slide1.xml";

    [Theory]
    [InlineData("chart", "/chart")]
    [InlineData("waterfall", "/chartEx")]
    [InlineData("embedded", "/oleObject")]
    [InlineData("ink", "/customXml")]
    public void ObjectsInACopiedGroupHaveTheirOwnPartsAndIds(string kind, string relationship) {
        using var presentation = PowerPointDocument.Load(new MemoryStream(GroupedObject(kind), writable: false));
        PowerPointSlide slide = presentation.Slides[0];

        slide.Shapes.OfType<PowerPointGroupShape>().Single().Duplicate(OfficeLength.Points(20));

        // Saving separates shared parts too, so the copy is checked before.
        Assert.Equal(2, slide.PartRef.InternalRelationships().Where(edge => edge.Type.EndsWith(relationship, StringComparison.Ordinal))
            .Select(edge => edge.TargetPart.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count());
        AssertSeparate(presentation.ToBytes(), relationship, wholeSlide: true);
    }

    [Theory]
    [InlineData("chart", "/chart")]
    [InlineData("waterfall", "/chartEx")]
    [InlineData("embedded", "/oleObject")]
    [InlineData("ink", "/customXml")]
    public void SavingSeparatesObjectsThatShareAPart(string kind, string relationship) {
        byte[] shared = Edit(GroupedObject(kind), (package, slide) => {
            XElement group = slide.Descendants(P + "grpSp").Single();
            group.AddAfterSelf(new XElement(group));
        });
        using var presentation = PowerPointDocument.Load(new MemoryStream(shared, writable: false));

        byte[] saved = presentation.ToBytes();

        AssertSeparate(saved, relationship, wholeSlide: false);
        // A file whose objects are separate is left alone.
        using var again = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal(ReadPart(saved, SlidePart), ReadPart(again.ToBytes(), SlidePart));
    }

    [Fact]
    public void SavingSeparatesAChartTwoSlidesShare() {
        using var source = PowerPointDocument.Create();
        source.AddSlide().AddChart();
        source.DuplicateSlide(0);
        string first = ChartOf(source, 0);
        byte[] shared = Edit(source.ToBytes(), (package, _) => {
            const string second = "/ppt/slides/_rels/slide2.xml.rels";
            XDocument edges = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(second)));
            edges.Root!.Elements().Single(edge => ((string)edge.Attribute("Type")!).EndsWith("/chart", StringComparison.Ordinal)).SetAttributeValue("Target", first);
            byte[] bytes = Encoding.UTF8.GetBytes(edges.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(second, bytes, bytes.Length);
        });

        using var presentation = PowerPointDocument.Load(new MemoryStream(shared, writable: false));
        using var saved = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes(), writable: false));

        Assert.NotEqual(ChartOf(saved, 0), ChartOf(saved, 1));

        static string ChartOf(PowerPointDocument deck, int slide) => deck.Slides[slide].PartRef.RelatedPart(R.NamespaceName + "/chart").Name;
    }

    [Fact]
    public void ACopiedDiagramInAGroupHasItsOwnStoredDrawing() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates", "PowerPointAdvancedRoadmap.pptx");
        using var presentation = PowerPointDocument.Load(path);
        PowerPointSlide slide = presentation.Slides.First(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        slide.GroupShapes(new PowerPointShape[] { slide.Shapes.OfType<PowerPointSmartArt>().Single(), slide.Shapes.First(shape => shape is PowerPointTextBox) }).Duplicate();

        using var package = OfficeOpcPackage.Open(new MemoryStream(presentation.ToBytes(), writable: false));
        foreach (string type in new[] { "/diagramData", "/diagramLayout", "/diagramQuickStyle", "/diagramColors", "/diagramDrawing" }) {
            string?[] parts = package.GetRelationships(slide.PackagePartName).Where(edge => edge.Type.EndsWith(type, StringComparison.Ordinal)).Select(edge => edge.TargetPartName).ToArray();
            Assert.Equal(2, parts.Length);
            Assert.Equal(2, parts.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        }
    }

    [Fact]
    public void ACopiedWaterfallChartCanBeChangedOnItsOwn() {
        using var presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointChart copy = Assert.IsType<PowerPointChart>(slide.AddChart(OfficeChartType.Waterfall, Data("Original")).Duplicate(OfficeLength.Points(10)));
        copy.UpdateData(Data("Copy"));

        byte[] saved = presentation.ToBytes();
        AssertSeparate(saved, "/chartEx", wholeSlide: true);
        using var package = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
        string[] charts = package.GetRelationships(SlidePart).Where(edge => edge.Type.EndsWith("/chartEx", StringComparison.Ordinal)).Select(edge => ReadPart(saved, edge.TargetPartName!)).ToArray();
        Assert.Single(charts, chart => chart.Contains("Original"));
        Assert.Single(charts, chart => chart.Contains("Copy"));
    }

    private static OfficeChartData Data(string name) => new(new[] { "A", "B" }, new[] { new OfficeSeries(name, new[] { 1d, 2d }) });

    // A group with the object and a box. Office wraps newer charts and ink in alternate content, which has the object's id twice.
    private static byte[] GroupedObject(string kind) {
        using var source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide();
        switch (kind) {
            case "chart": slide.AddChart(); break;
            case "waterfall": slide.AddChart(OfficeChartType.Waterfall, Data("Sales")); break;
            case "embedded":
                using (var storage = new MemoryStream()) {
                    using (RootStorage root = RootStorage.Create(storage, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen))
                    using (CfbStream contents = root.CreateStream("CONTENTS")) contents.Write(new byte[] { 1, 2, 3 }, 0, 3);
                    storage.Position = 0;
                    slide.AddEmbeddedObject(storage, "Package");
                }
                break;
            default: slide.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(50), OfficeLength.Points(50)); break;
        }
        slide.AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(20), OfficeLength.Points(20));
        slide.GroupShapes(slide.Shapes);
        if (kind is "chart" or "embedded") return source.ToBytes();
        return Edit(source.ToBytes(), (package, markup) => {
            XElement shape = markup.Descendants(P + "grpSp").Single().Elements().First(element => element.Name.LocalName is "graphicFrame" or "sp");
            string id = (string)shape.Descendants(P + "cNvPr").First().Attribute("id")!;
            XElement shown = shape, fallback = new(P + "sp", new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", id), new XAttribute("name", "Shown instead")),
                new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")), new XElement(P + "spPr"));
            XNamespace required = "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex";
            if (kind == "ink") {
                required = "http://schemas.microsoft.com/office/powerpoint/2010/main";
                package.CreateBinaryPart("/ppt/ink/ink1.xml", "application/inkml+xml", Encoding.UTF8.GetBytes("<ink xmlns=\"http://www.w3.org/2003/InkML\"><trace>0 0, 5 5</trace></ink>"));
                string ink = package.AddRelationship(SlidePart, R.NamespaceName + "/customXml", "/ppt/ink/ink1.xml");
                shown = new XElement(P + "contentPart", new XAttribute(R + "id", ink), new XElement(required + "nvContentPartPr",
                    new XElement(required + "cNvPr", new XAttribute("id", id), new XAttribute("name", "Ink")), new XElement(required + "cNvContentPartPr"), new XElement(required + "nvPr")));
            }
            shape.ReplaceWith(new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute(XNamespace.Xmlns + "needed", required.NamespaceName), new XAttribute("Requires", "needed"), shown),
                new XElement(Mc + "Fallback", fallback)));
        });
    }

    private static byte[] Edit(byte[] file, Action<OfficeOpcEditablePackage, XDocument> change) {
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(file, writable: false));
        XDocument slide = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(SlidePart)));
        change(package, slide);
        byte[] markup = Encoding.UTF8.GetBytes(slide.ToString(SaveOptions.DisableFormatting));
        package.ReplacePart(SlidePart, markup, markup.Length);
        using var saved = new MemoryStream();
        package.Save(saved);
        return saved.ToArray();
    }

    private static string ReadPart(byte[] file, string name) {
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(file, writable: false));
        return Encoding.UTF8.GetString(package.ReadPartBytes(name));
    }

    private static void AssertSeparate(byte[] file, string relationship, bool wholeSlide) {
        using var package = OfficeOpcPackage.Open(new MemoryStream(file, writable: false));
        OfficeOpcRelationship[] edges = package.GetRelationships(SlidePart).Where(edge => edge.Type.EndsWith(relationship, StringComparison.Ordinal)).ToArray();
        XElement[] shown = XDocument.Parse(ReadPart(file, SlidePart)).Descendants().Where(element => !element.Ancestors(Mc + "Fallback").Any()).ToArray();
        string?[] parts = shown.Attributes(R + "id").Select(id => edges.SingleOrDefault(edge => edge.Id == id.Value)?.TargetPartName).Where(part => part != null).ToArray();
        Assert.Equal(2, parts.Length);
        Assert.Equal(2, parts.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        // Two shapes without parts of their own can share an id in a file that was damaged before.
        string[] ids = shown.Where(element => element.Name.LocalName == "cNvPr" && (wholeSlide || element.Ancestors().Any(shape => shape.Name.LocalName is "graphicFrame" or "contentPart"))).Select(element => (string)element.Attribute("id")!).ToArray();
        Assert.Equal(ids.Length, ids.Distinct().Count());
    }
}
