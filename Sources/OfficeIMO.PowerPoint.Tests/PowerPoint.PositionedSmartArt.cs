using OfficeIMO.Core.Internal.OpenXml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointPositionedSmartArt {
    [Fact]
    public void VerticalProcessArrowsKeepTheirWideShaftWhenPowerPointRedraws() {
        using var deck = PowerPointDocument.Create();
        deck.AddSlide().AddSmartArt(OfficeDiagramKind.VerticalProcess, new[] { "Plan", "Build", "Test", "Ship", "Run" });
        var bytes = deck.ToBytes();
        using var package = PresentationDocument.Open(new MemoryStream(bytes), false);
        var slide = Assert.Single(package.PresentationPart!.SlideParts);
        var drawing = Assert.Single(slide.DiagramPersistLayoutParts).Uri.OriginalString.TrimStart('/');
        var layout = Assert.Single(slide.DiagramLayoutDefinitionParts).Uri.OriginalString.TrimStart('/');
        Assert.All(PackageEntries.ReadXml(bytes, layout).Descendants().Where(node => node.Name.LocalName == "adj"),
            node => Assert.Equal(0.7, (double)node.Attribute("val")!));
        var guides = PackageEntries.ReadXml(bytes, drawing).Descendants().Where(node => node.Name.LocalName == "gd").ToList();
        Assert.Equal(Enumerable.Repeat(new[] { ("adj1", "val 70000"), ("adj2", "val 50000") }, 5).SelectMany(pair => pair),
            guides.Select(guide => ((string)guide.Attribute("name")!, (string)guide.Attribute("fmla")!)));
    }

    [Fact]
    public void EditingOrResizingFitsAllLabelsOfTheStoredDrawingAtOneSize() {
        using var deck = PowerPointDocument.Create();
        var art = deck.AddSlide().AddSmartArt(OfficeDiagramKind.ChevronProcess, new[] { "Plan", "Build", "Ship" },
            new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(480), OfficeLength.Points(200)));
        int created = LabelSize(deck);

        art.NodeTexts[1] = "Build and test the new release candidate";
        int edited = LabelSize(deck);
        art.Width = OfficeLength.Points(640);

        Assert.True(edited < created);
        Assert.True(LabelSize(deck) > edited);
    }

    [Fact]
    public void ResizingFitsEveryLineOfALabel() {
        using var deck = PowerPointDocument.Create();
        var art = deck.AddSlide().AddSmartArt(OfficeDiagramKind.HorizontalList, new[] { "A\nB\nC\nD\nE" },
            new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(200)));
        art.NodeTexts[0] = "A\nB\nC\nD\nE";

        art.Height = OfficeLength.Points(100);

        Assert.InRange(LabelSize(deck), 500, 2000);
    }

    [Fact]
    public void ALabelTooLongToWrapGetsTheSmallestSize() {
        using var deck = PowerPointDocument.Create();
        deck.AddSlide().AddSmartArt(OfficeDiagramKind.HorizontalList, new[] { string.Concat(Enumerable.Repeat("x ", 4000)) },
            new OfficeRect(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(100000), OfficeLength.Points(100)));

        Assert.Equal(500, LabelSize(deck));
    }

    private static int LabelSize(PowerPointDocument deck) {
        var bytes = deck.ToBytes();
        using var package = PresentationDocument.Open(new MemoryStream(bytes), false);
        var drawing = Assert.Single(Assert.Single(package.PresentationPart!.SlideParts).DiagramPersistLayoutParts).Uri.OriginalString.TrimStart('/');
        return Assert.Single(PackageEntries.ReadXml(bytes, drawing).Descendants()
            .Where(node => node.Name.LocalName == "rPr").Select(node => (int)node.Attribute("sz")!).Distinct());
    }

    [Fact]
    public void StoredDrawingPaintsNodesInTheThemeColorsItsColorSchemeNames() {
        using var deck = PowerPointDocument.Create();
        deck.AddSlide().AddSmartArt(OfficeDiagramKind.VerticalProcess, new[] { "Plan", "Build", "Test" });
        var bytes = deck.ToBytes();
        using var package = PresentationDocument.Open(new MemoryStream(bytes), false);
        var slide = Assert.Single(package.PresentationPart!.SlideParts);
        Assert.Equal("urn:microsoft.com/office/officeart/2005/8/colors/accent1_2",
            (string)PackageEntries.ReadXml(bytes, Assert.Single(slide.DiagramColorsParts).Uri.OriginalString.TrimStart('/')).Root!.Attribute("uniqueId")!);
        var drawing = PackageEntries.ReadXml(bytes, Assert.Single(slide.DiagramPersistLayoutParts).Uri.OriginalString.TrimStart('/'));
        // accent1_2 fills each node with the first accent and writes its text in the light colour, as PowerPoint redraws it.
        var nodes = drawing.Descendants().Where(node => node.Name.LocalName == "sp").ToList();
        Assert.Equal(3, nodes.Count);
        Assert.All(nodes, node => {
            var fill = node.Elements().Single(element => element.Name.LocalName == "spPr").Elements().Single(element => element.Name.LocalName == "solidFill");
            Assert.Equal("accent1", (string)fill.Elements().Single(color => color.Name.LocalName == "schemeClr").Attribute("val")!);
            var text = node.Descendants().Single(element => element.Name.LocalName == "rPr").Elements().Single(element => element.Name.LocalName == "solidFill");
            Assert.Equal("lt1", (string)text.Elements().Single(color => color.Name.LocalName == "schemeClr").Attribute("val")!);
        });
    }

    [Theory]
    [InlineData(false, "3F64D7")]
    [InlineData(true, "DC7536")]
    public void CachedDrawingFollowsTheSlidesEffectiveColorMap(bool slideUsesLayoutMapping, string expectedFill) {
        using var deck = PowerPointDocument.Create();
        var slide = deck.AddSlide();
        slide.AddSmartArt(OfficeDiagramKind.VerticalProcess, new[] { "Plan", "Build" });
        // The layout maps accent1 to the theme's second accent; a slide that asks for the master's mapping ignores that.
        var layout = PowerPointPackageFixture.LayoutPart(slide);
        var masterMap = PowerPointPackageFixture.MasterPart(layout).Root.Child(OfficeXmlNamespaces.PresentationML, "clrMap");
        var layoutMap = new DocumentFormat.OpenXml.Drawing.OverrideColorMapping();
        layoutMap.SetAttributes(new DocumentFormat.OpenXml.Presentation.ColorMap(System.Text.Encoding.UTF8.GetString(masterMap.OuterXml())).GetAttributes());
        layoutMap.Accent1 = DocumentFormat.OpenXml.Drawing.ColorSchemeIndexValues.Accent2;
        layout.Root.RemoveChildren(OfficeXmlNamespaces.PresentationML, "clrMapOvr");
        layout.Root.InsertBefore(PowerPointPackageFixture.ReadNode(new DocumentFormat.OpenXml.Presentation.ColorMapOverride(layoutMap)),
            layout.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").NextSibling);
        layout.MarkEdited();
        PowerPointPackageFixture.SetSlideChild(slide, "clrMapOvr", slideUsesLayoutMapping ? null
            : new DocumentFormat.OpenXml.Presentation.ColorMapOverride(new DocumentFormat.OpenXml.Drawing.MasterColorMapping()));

        using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        Assert.True(reopened.Slides[0].SmartArts.Single().TryCreateCachedDrawing(out var group, out var reason), reason);
        Assert.Equal(2, group.Shapes.Count);
        Assert.All(group.Shapes, node => Assert.Equal(expectedFill, node.FillColor!.Value.ToRgbHex()));
    }

    [Fact]
    public void CachedDrawingTextKeepsTheLightThemeSlotOnADarkMappedMaster() {
        using var deck = PowerPointDocument.Create();
        var slide = deck.AddSlide();
        slide.AddSmartArt(OfficeDiagramKind.VerticalProcess, new[] { "Plan", "Build" });
        var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide));
        // A dark master maps the background role to dk1; the drawing's lt1 text still names the light slot itself.
        var map = master.Root.Child(OfficeXmlNamespaces.PresentationML, "clrMap");
        map.SetAttribute(OfficeXmlNamespaces.None, "bg1", "dk1"); map.SetAttribute(OfficeXmlNamespaces.None, "tx1", "lt1");
        map.SetAttribute(OfficeXmlNamespaces.None, "bg2", "dk2"); map.SetAttribute(OfficeXmlNamespaces.None, "tx2", "lt2");
        master.MarkEdited();
        // A light slot other than white, so the text can't pass by being painted a fixed colour.
        const string light = "F2E6C9";
        var stream = new MemoryStream();
        byte[] saved = deck.ToBytes();
        stream.Write(saved, 0, saved.Length);
        using (var package = PresentationDocument.Open(stream, true)) {
            var slot = package.PresentationPart!.SlideMasterParts.Single().ThemePart!.Theme.ThemeElements!.ColorScheme!.Light1Color!;
            slot.RemoveAllChildren();
            slot.Append(new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = light });
        }

        stream.Position = 0;
        using var reopened = PowerPointDocument.Load(stream);
        Assert.True(reopened.Slides[0].SmartArts.Single().TryCreateCachedDrawing(out var group, out var reason), reason);
        var runs = group.TextBoxes.SelectMany(box => box.Paragraphs).SelectMany(paragraph => paragraph.Runs).ToList();
        Assert.Equal(2, runs.Count);
        Assert.All(runs, run => Assert.Equal(light, run.Color!.Value.ToRgbHex(), ignoreCase: true));
    }

    [Fact]
    public void ResizingKeepsNodeIdentityAndTextGeometryWhenPaintOrderDiffers() {
        using var deck = PowerPointDocument.Create();
        deck.AddSlide().AddSmartArt(OfficeDiagramKind.ChevronProcess, new[] { "Plan", "Review", "Ship" });
        var bytes = deck.ToBytes();
        using var package = PresentationDocument.Open(new MemoryStream(bytes), false);
        var slide = Assert.Single(package.PresentationPart!.SlideParts);
        var drawing = Assert.Single(slide.DiagramPersistLayoutParts).Uri.OriginalString.TrimStart('/');
        var layout = Assert.Single(slide.DiagramLayoutDefinitionParts).Uri.OriginalString.TrimStart('/');
        var centers = PackageEntries.ReadXml(bytes, layout).Descendants().Where(node =>
            (string?)node.Attribute("type") == "ctrX" && (string?)node.Attribute("refType") == "w").ToList();
        Assert.Equal(3, centers.Count);
        Assert.Equal(1d / 6, (double)centers[0].Attribute("fact")!, 5);
        // PowerPoint redraws from the layout, so it needs the same shallow tip as the cached shapes to leave room for text.
        Assert.Equal(new[] { 0.25, 0.25, 0.25 }, PackageEntries.ReadXml(bytes, layout).Descendants()
            .Where(node => node.Name.LocalName == "adj").Select(node => (double)node.Attribute("val")!));
        Assert.Equal(new[] { "val 25000", "val 25000", "val 25000" }, PackageEntries.ReadXml(bytes, drawing).Descendants()
            .Where(node => node.Name.LocalName == "gd").Select(node => (string)node.Attribute("fmla")!));
        var reordered = PackageEntries.RewriteXml(bytes, drawing, root => {
            var ns = root.Name.Namespace;
            var first = root.Descendants(ns + "sp").First();
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var size = first.Descendants(a + "ext").Single();
            first.Element(ns + "txBody")!.AddAfterSelf(new XElement(ns + "txXfrm", new XAttribute("rot", 60000),
                new XElement(a + "ext", new XAttribute("cx", (long)size.Attribute("cx")! / 3),
                    new XAttribute("cy", (long)size.Attribute("cy")! / 4))));
            first.Remove();
            root.Element(ns + "spTree")!.Add(first);
        });
        using var loaded = PowerPointDocument.Load(new MemoryStream(reordered));
        var diagram = loaded.Slides[0].SmartArts.Single();
        diagram.Resize(OfficeLength.Emus(1), OfficeLength.Zero);
        using var restored = PowerPointDocument.Load(new MemoryStream(loaded.ToBytes()));
        restored.Slides[0].SmartArts.Single().Resize(OfficeLength.Points(360), OfficeLength.Points(180));
        var finalBytes = restored.ToBytes();
        using var result = PresentationDocument.Open(new MemoryStream(finalBytes), false);
        var validator = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365);
        var errors = validator.Validate(result).Select(error => error.Description + " " + error.Path?.XPath);
        Assert.Equal(string.Empty, string.Join(Environment.NewLine, errors));
        var saved = PackageEntries.ReadXml(finalBytes, drawing);
        var plan = saved.Descendants().Single(e => e.Name.LocalName == "sp" && e.Value == "Plan");
        var offsets = plan.Descendants().Where(e => e.Name.LocalName == "off").Select(e => (long)e.Attribute("x")!).ToList();
        var sizes = plan.Descendants().Where(e => e.Name.LocalName == "ext" && e.Attribute("cx") != null).ToList();
        Assert.Equal(2, sizes.Count);
        Assert.Equal(1d / 3, (double)sizes[1].Attribute("cx")! / (double)sizes[0].Attribute("cx")!, 5);
        Assert.Equal(0.25, (double)sizes[1].Attribute("cy")! / (double)sizes[0].Attribute("cy")!, 5);
        Assert.Equal(2, offsets.Count);
        Assert.Equal(offsets[0], offsets[1]);
        Assert.InRange(offsets[0], 0L, OfficeLength.Points(2).ToEmus());
    }

    [Fact]
    public void TextEditsKeepTheNativeDiagramAndCachedShapesInSync() {
        var kinds = new[] { OfficeDiagramKind.ChevronProcess, OfficeDiagramKind.VerticalProcess, OfficeDiagramKind.HorizontalList };
        using var deck = PowerPointDocument.Create();
        foreach (var kind in kinds) deck.AddSlide().AddSmartArt(kind, new[] { "Plan", "Build", "Ship" });
        using var loaded = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        foreach (var slide in loaded.Slides) {
            var diagram = slide.SmartArts.Single();
            diagram.NodeTexts[1] = "Review";
            diagram.Resize(OfficeLength.Points(360), OfficeLength.Points(180));
        }
        byte[] bytes = loaded.ToBytes();
        using var reopened = PowerPointDocument.Load(new MemoryStream(bytes));
        for (int i = 0; i < kinds.Length; i++) {
            var diagram = reopened.Slides[i].SmartArts.Single();
            Assert.True(diagram.TryGetOfficeDiagramSnapshot(out var snapshot));
            Assert.Equal(kinds[i], snapshot.Kind);
            Assert.Equal("Review", diagram.NodeTexts[1]);
            Assert.True(diagram.TryCreateCachedDrawing(out var group, out var reason), reason);
            Assert.Equal(3, group.Shapes.Count);
            var rendered = OfficeDiagramDrawingRenderer.Render(snapshot, includeBackground: false).Shapes;
            Assert.Equal(3, rendered.Count);
            Assert.Equal(kinds[i] == OfficeDiagramKind.VerticalProcess, rendered[2].Y > rendered[0].Y);
            Assert.Equal(kinds[i] != OfficeDiagramKind.VerticalProcess, rendered[2].X > rendered[0].X);
            for (int node = 0; node < rendered.Count; node++) {
                Assert.Equal(rendered[node].Shape.Width, group.Shapes[node].Width.ToPoints(), 3);
                Assert.Equal(rendered[node].Shape.Height, group.Shapes[node].Height.ToPoints(), 3);
            }
        }
        using var package = PresentationDocument.Open(new MemoryStream(bytes), false);
        foreach (var slide in package.PresentationPart!.SlideParts) {
            var cache = Assert.Single(slide.DiagramPersistLayoutParts);
            using var stream = cache.GetStream();
            var labels = System.Xml.Linq.XElement.Load(stream).Descendants().Where(node => node.Name.LocalName == "t");
            Assert.Equal(new[] { "Plan", "Review", "Ship" }, labels.Select(node => node.Value));
        }
        var validator = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365);
        Assert.Empty(validator.Validate(package).Select(error => error.Description + " " + error.Path?.XPath));
    }
}
