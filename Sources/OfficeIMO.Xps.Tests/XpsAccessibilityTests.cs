using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Xps;
using Xunit;
using static OfficeIMO.Xps.Tests.XpsLogicalStructureTests;

namespace OfficeIMO.Xps.Tests;

public sealed class XpsAccessibilityTests {
    [Fact]
    public void GraphicObjectNamesConsumeTheProjectionTextBudget() {
        var doc = Described(XpsFormat.OpenXps, false);
        var page = doc.Pages[0];
        var xml = page.GetMarkup();
        XElement original = xml.Elements().Single();
        string largeName = new('n', 900_000);
        for (int index = 0; index < 18; index++) {
            var element = new XElement(original);
            element.SetAttributeValue("Name", largeName);
            element.SetAttributeValue("AutomationProperties.Name", "x");
            element.Attribute("AutomationProperties.HelpText")?.Remove();
            xml.Add(element);
        }
        page.ReplaceMarkup(xml);

        Assert.Throws<InvalidDataException>(() => doc.ToOfficeDocumentModel());
    }

    private const string Short = "A dog & its bowl";
    private const string Long = "A brown dog beside a <blue> bowl. 犬";
    private const string Alternative = Short + "\n" + Long;

    [Theory]
    [InlineData(XpsFormat.Xps, false)]
    [InlineData(XpsFormat.Xps, true)]
    [InlineData(XpsFormat.OpenXps, false)]
    [InlineData(XpsFormat.OpenXps, true)]
    public void AuthoredGraphicDescriptionsReachSvgFigureTagsAndReaderAssets(XpsFormat format, bool canvas) {
        var doc = Described(format, canvas); var page = doc.Pages[0];
        page.ReplaceStoryFragmentsMarkup(Fragments(doc, null, null, new XElement(doc.StructureNamespace + "FigureStructure",
            new XElement(doc.StructureNamespace + "NamedElement", new XAttribute("NameReference", "Graphic")))));
        doc = XpsDocument.Load(doc.ToBytes()); page = doc.Pages[0];
        var native = Assert.Single(Assert.Single(doc.ReadLogicalStructure().Stories).Blocks).Children[0].Content!;
        Assert.Equal(Short, native.AccessibilityName); Assert.Equal(Long, native.AccessibilityHelpText);
        var svg = XElement.Parse(page.ToSvg().Svg); XNamespace ns = svg.Name.Namespace;
        Assert.Equal(Short, Assert.Single(svg.Descendants(ns + "title")).Value);
        Assert.Equal(Long, Assert.Single(svg.Descendants(ns + "desc")).Value);
        var read = PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        Assert.Equal(Alternative, Assert.Single(read.Inspect().TaggedContent!.StructureElements, e => e.StructureType == "Figure").AlternateText);
        var model = doc.ToOfficeDocumentModel();
        var asset = Assert.Single(model.Assets);
        Assert.Equal(Short, asset.Title); Assert.Equal(Alternative, asset.AltText);
        Assert.Equal(1, asset.Location.Page); Assert.Null(asset.PayloadBytes);
        var result = doc.ReadDocument();
        var restored = OfficeDocumentReadResultJson.Deserialize(OfficeDocumentReadResultJson.Serialize(result));
        Assert.Equal(Short, Assert.Single(restored.Assets).Title);
        Assert.Equal(Alternative, Assert.Single(restored.Assets).AltText);
        Assert.Empty(result.Blocks); Assert.Empty(result.Chunks);
        Assert.Equal(OfficeColor.FromRgb(51, 102, 153), OfficeDrawingRasterRenderer.Render(page.ToDrawing(), scale: 1).GetPixel(20, 20));
    }

    [Theory]
    [InlineData(XpsFormat.Xps)]
    [InlineData(XpsFormat.OpenXps)]
    public void DescriptionsDoNotInventNativeStoryStructureOrSearchText(XpsFormat format) {
        var doc = Described(format, false);
        Assert.False(doc.ReadLogicalStructure().HasNativeStructure);
        Assert.Single(doc.ReadDocument().Assets);
        var read = PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        Assert.Null(read.Inspect().TaggedContent); Assert.Empty(read.Pages[0].GetTextSpans());
    }

    [Fact]
    public void FigureDescriptionUsesEveryAuthoredTargetInReferenceOrder() {
        var doc = Described(XpsFormat.OpenXps, false); var page = doc.Pages[0]; var xml = page.GetMarkup();
        var extra = new XElement(xml.Elements().Single()); extra.SetAttributeValue("Name", "Second");
        extra.SetAttributeValue("AutomationProperties.Name", "Second graphic"); extra.Attribute("AutomationProperties.HelpText")!.Remove();
        xml.Add(extra); page.ReplaceMarkup(xml);
        page.ReplaceStoryFragmentsMarkup(Fragments(doc, null, null, new XElement(doc.StructureNamespace + "FigureStructure",
            new XElement(doc.StructureNamespace + "NamedElement", new XAttribute("NameReference", "Second")),
            new XElement(doc.StructureNamespace + "NamedElement", new XAttribute("NameReference", "Graphic")))));
        var read = PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        Assert.Equal("Second graphic\n" + Alternative, Assert.Single(read.Inspect().TaggedContent!.StructureElements, e => e.StructureType == "Figure").AlternateText);
    }

    [Fact]
    public void PreviewPageLimitDoesNotCountDescriptionOnlyAssets() {
        var doc = Described(XpsFormat.OpenXps, false); var page = doc.Pages[0]; var xml = page.GetMarkup();
        var first = xml.Elements().Single();
        for (int i = 0; i < 512; i++) {
            var extra = new XElement(first); extra.Attribute("Name")!.Remove(); xml.Add(extra);
        }
        page.ReplaceMarkup(xml); doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(80)));
        var model = doc.ToOfficeDocumentModel(new XpsDocumentModelOptions { IncludeSvgPreviewAssets = true });
        Assert.Equal(2, model.Assets.Count(asset => asset.Kind == "page-preview"));
        Assert.Equal(513, model.Assets.Count(asset => asset.Kind == "graphic-description"));
    }

    internal static XpsDocument Described(XpsFormat format, bool canvas) {
        var doc = XpsDocument.Create(new XpsCreateOptions { Format = format }); var page = doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(80))).AddPath("M10,10H70V60H10Z", OfficeColor.Parse("#336699")).Page;
        var xml = page.GetMarkup(); XElement element = xml.Elements().Single();
        if (canvas) { element.Remove(); element = new XElement(xml.Name.Namespace + "Canvas", element); xml.Add(element); }
        element.SetAttributeValue("Name", "Graphic"); element.SetAttributeValue("AutomationProperties.Name", Short);
        element.SetAttributeValue("AutomationProperties.HelpText", Long); page.ReplaceMarkup(xml);
        return doc;
    }
}
