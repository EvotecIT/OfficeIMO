using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointCompatibilityRoundTripTests {
    private const string CustomXml = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXml";
    private const string CustomXmlProps = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "customXmlProps";
    private const string PropertiesContentType = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";

    [Theory]
    [InlineData(true, "Choice")]
    [InlineData(false, "Fallback")]
    public void ImagePlacementUsesOnlyTheApplicableCompatibilityBranch(bool supportedChoice, string expectedLabel) {
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        using var authored = PowerPointDocument.Create();
        PowerPointSlide slide = authored.AddSlide();
        using var image = File.OpenRead(Path.Combine(RepositoryTestPaths.Find(), "OfficeIMO.TestAssets", "Images", "EvotecLogo.png"));
        slide.AddImage(image, OfficeImageFormat.Png);
        byte[] fixture = PowerPointUnchangedSaveTests.Rewrite(authored.ToBytes(), slide.PartRef.Name.TrimStart('/'), xml => {
            XElement root = XElement.Parse(xml);
            XElement picture = root.Descendants(p + "pic").Single();
            picture.ReplaceWith(new XElement(mc + "AlternateContent",
                new XElement(mc + "Choice", new XAttribute("Requires", "feature"),
                    new XAttribute(XNamespace.Xmlns + "feature", supportedChoice
                        ? "http://schemas.microsoft.com/office/powerpoint/2010/main" : "urn:sample:future-picture"),
                    Picture("Choice", hidden: supportedChoice)),
                new XElement(mc + "Fallback", Picture("Fallback", hidden: !supportedChoice))));
            return root.ToString(SaveOptions.DisableFormatting);

            XElement Picture(string label, bool hidden) {
                var copy = new XElement(picture);
                XElement drawing = copy.Element(p + "nvPicPr")!.Element(p + "cNvPr")!;
                drawing.SetAttributeValue("descr", label + " description");
                drawing.SetAttributeValue("title", label + " title");
                drawing.SetAttributeValue("hidden", hidden ? "1" : "0");
                return copy;
            }
        });
        using var source = PowerPointDocument.Load(new MemoryStream(fixture));
        source.Slides[0].AddTextBox("Edited slide");

        using var reopened = PowerPointDocument.Load(new MemoryStream(source.ToBytes()));
        PowerPointPartRef part = reopened.Slides[0].PartRef;
        Assert.Single(part.Root.Descendants(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent"));
        var (owner, id, _) = Assert.Single(PowerPointImageAssets.Enumerate(part, includeNotes: false, CancellationToken.None));
        var (alt, title, hidden) = Assert.Single(PowerPointImageAssets.Placements(owner, id));
        Assert.Equal(expectedLabel + " description", alt);
        Assert.Equal(expectedLabel + " title", title);
        Assert.True(hidden);
    }

    [Theory]
    [InlineData(false, "application/xml")]
    [InlineData(true, "application/xml")]
    [InlineData(false, "text/xml")]
    [InlineData(true, "text/xml")]
    public void CopyingASlidePreservesItsCustomXmlAndProperties(bool duplicate, string contentType) {
        const string dataName = "/customXml/item1.xml";
        const string propertiesName = "/customXml/itemProps1.xml";
        byte[] data = Encoding.UTF8.GetBytes("<data xmlns='urn:sample:invoice'><!-- keep spacing --> 42 </data>");
        byte[] properties = Encoding.UTF8.GetBytes(
            "<ds:datastoreItem xmlns:ds='http://schemas.openxmlformats.org/officeDocument/2006/customXml' " +
            "ds:itemID='{38FF3AFD-948C-491E-B3D0-7E09F2E38738}'><ds:schemaRefs/></ds:datastoreItem>");
        using var authored = PowerPointDocument.Create();
        string slideName = authored.AddSlide().PartRef.Name;
        using var input = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes()));
        input.CreateBinaryPart(dataName, contentType, data);
        input.CreateBinaryPart(propertiesName, PropertiesContentType, properties);
        input.AddRelationship(slideName, CustomXml, dataName, id: "rIdCustomData");
        input.AddRelationship(dataName, CustomXmlProps, propertiesName, id: "rIdCustomProperties");
        using var fixture = new MemoryStream();
        input.Save(fixture);
        fixture.Position = 0;
        using var source = PowerPointDocument.Load(fixture);
        using var destination = PowerPointDocument.Create();

        PowerPointDocument target = duplicate ? source : destination;
        PowerPointSlide copied = duplicate ? target.DuplicateSlide(0) : target.ImportSlide(source, 0);

        using var reopened = PowerPointDocument.Load(new MemoryStream(target.ToBytes()));
        var saved = reopened.Slides.Single(slide => slide.PartRef.Name == copied.PartRef.Name);
        PowerPointRelationship payload = Assert.Single(saved.PartRef.InternalRelationships(CustomXml));
        Assert.Equal("rIdCustomData", payload.Id);
        Assert.Equal(contentType, payload.TargetPart.ContentType);
        Assert.Equal(data, payload.TargetPart.ReadBytes());
        PowerPointRelationship metadata = Assert.Single(payload.TargetPart.InternalRelationships(CustomXmlProps));
        Assert.Equal("rIdCustomProperties", metadata.Id);
        Assert.Equal(PropertiesContentType, metadata.TargetPart.ContentType);
        Assert.Equal(properties, metadata.TargetPart.ReadBytes());
        if (duplicate) {
            Assert.NotEqual(dataName, payload.TargetPart.Name);
            Assert.NotEqual(propertiesName, metadata.TargetPart.Name);
        }
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    [InlineData(true, false)]
    public void AnimationInspectionReportsOnlyTheApplicableTimingBranch(bool wrapTiming, bool supportedChoice) {
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        using var authored = PowerPointDocument.Create();
        string slideName = authored.AddSlide().PartRef.Name.TrimStart('/');
        byte[] fixture = PowerPointUnchangedSaveTests.Rewrite(authored.ToBytes(), slideName, xml => {
            XElement slide = XElement.Parse(xml);
            var choice = new XElement(mc + "Choice", new XAttribute("Requires", "feature"),
                new XAttribute(XNamespace.Xmlns + "feature", supportedChoice
                    ? "http://schemas.microsoft.com/office/powerpoint/2010/main" : "urn:sample:future-timing"));
            var fallback = new XElement(mc + "Fallback");
            XElement alternate = new(mc + "AlternateContent", choice, fallback);
            if (wrapTiming) {
                choice.Add(Timing(Node(12)));
                fallback.Add(Timing(Node(24)));
                slide.Add(alternate);
            } else {
                choice.Add(Node(12));
                fallback.Add(Node(24));
                slide.Add(Timing(alternate));
            }
            return slide.ToString(SaveOptions.DisableFormatting);
        });
        using var source = PowerPointDocument.Load(new MemoryStream(fixture));
        source.Slides[0].AddTextBox("Edited slide");

        using var reopened = PowerPointDocument.Load(new MemoryStream(source.ToBytes()));
        PowerPointAnimationReport report = reopened.InspectAnimations();
        Assert.True(report.HasAnimations);
        PowerPointAnimationNode node = Assert.Single(report.Nodes);
        Assert.Equal(PowerPointAnimationKind.Parallel, node.Kind);
        Assert.Equal(supportedChoice ? "12" : "24", node.TimingId);

        XElement Timing(XElement content) => new(p + "timing", new XElement(p + "tnLst", content));
        XElement Node(uint id) => new(p + "par", new XElement(p + "cTn", new XAttribute("id", id)));
    }
}
