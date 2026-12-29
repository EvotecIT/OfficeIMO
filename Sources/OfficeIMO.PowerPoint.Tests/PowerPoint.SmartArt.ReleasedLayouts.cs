using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointSmartArtReleasedLayoutTests {
    private static readonly OfficeDiagramKind[] Kinds = {
        OfficeDiagramKind.Process, OfficeDiagramKind.Hierarchy, OfficeDiagramKind.Cycle, OfficeDiagramKind.List,
        OfficeDiagramKind.Matrix, OfficeDiagramKind.Pyramid, OfficeDiagramKind.Relationship
    };

    private static string Fixture => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "SmartArt", "smartart-4.1.0.pptx");

    [Theory]
    [InlineData(0, 1)]
    [InlineData(1, 4)]
    public void DiagramsOfVersion41StayRecognised(int slide, int items) {
        using PowerPointDocument deck = PowerPointDocument.Load(Fixture);

        OfficeDiagramSnapshot[] diagrams = deck.Slides[slide].SmartArts.Select(diagram =>
            diagram.TryGetOfficeDiagramSnapshot(out OfficeDiagramSnapshot snapshot) ? snapshot : null!).ToArray();

        Assert.DoesNotContain(null, diagrams);
        Assert.Equal(Kinds, diagrams.Select(diagram => diagram.Kind));
        Assert.All(diagrams, diagram => Assert.Equal(
            Enumerable.Range(1, items).Select(item => $"{diagram.Kind} {item}"), diagram.Nodes));
    }

    [Fact]
    public void AChangedLayoutOfVersion41IsNotDrawnAsTheOriginal() {
        using PowerPointDocument deck = PowerPointDocument.Load(Fixture);
        foreach (PowerPointPartRef part in deck.Slides[1].PartRef.RelatedParts(PowerPointSmartArt.DiagramLayoutRelationshipType)) {
            part.Root.ContentDescendants(OfficeXmlNamespaces.Diagram, "alg").First().SetAttribute("type", "sp");
            part.MarkEdited();
        }

        Assert.All(deck.Slides[1].SmartArts, diagram => Assert.False(diagram.TryGetOfficeDiagramSnapshot(out _)));
    }
}
