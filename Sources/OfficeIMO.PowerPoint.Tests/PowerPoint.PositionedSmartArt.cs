using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointPositionedSmartArt {
    [Fact]
    public void TextEditsKeepTheNativeDiagramAndCachedShapesInSync() {
        var kinds = new[] { OfficeDiagramKind.ChevronProcess, OfficeDiagramKind.VerticalProcess, OfficeDiagramKind.HorizontalList };
        using var deck = PowerPointDocument.Create();
        foreach (var kind in kinds) deck.AddSlide().AddSmartArt(kind, new[] { "Plan", "Build", "Ship" });
        using var loaded = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        foreach (var slide in loaded.Slides) slide.SmartArts.Single().NodeTexts[1] = "Review";
        byte[] bytes = loaded.ToBytes();
        using var reopened = PowerPointDocument.Load(new MemoryStream(bytes));
        for (int i = 0; i < kinds.Length; i++) {
            var diagram = reopened.Slides[i].SmartArts.Single();
            Assert.True(diagram.TryGetOfficeDiagramSnapshot(out var snapshot));
            Assert.Equal(kinds[i], snapshot.Kind);
            Assert.Equal("Review", diagram.NodeTexts[1]);
            Assert.True(diagram.TryCreateCachedDrawing(out var group, out var reason), reason);
            Assert.Equal(3, group.Shapes.Count);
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
