using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointSmartArtReleasedLayoutTests {
    private static readonly OfficeDiagramKind[] Kinds = {
        OfficeDiagramKind.Process, OfficeDiagramKind.Hierarchy, OfficeDiagramKind.Cycle, OfficeDiagramKind.List,
        OfficeDiagramKind.Matrix, OfficeDiagramKind.Pyramid, OfficeDiagramKind.Relationship,
        OfficeDiagramKind.ChevronProcess, OfficeDiagramKind.VerticalProcess, OfficeDiagramKind.HorizontalList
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditingADiagramOfVersion41GivesOnlyThatDiagramTheCurrentLayout(bool structure) {
        using PowerPointDocument deck = PowerPointDocument.Load(Fixture);
        PowerPointSlide slide = deck.Slides[1];
        byte[][] original = Layouts(slide);

        for (int index = 0; index < Kinds.Length; index++) {
            PowerPointSmartArt diagram = slide.SmartArts[index];
            // The structure of the three layouts with fixed places cannot be edited.
            if (structure && index < 7) {
                Assert.True(diagram.TryGetTopology(out PowerPointSmartArtTopology topology, out string diagnostic), diagnostic);
                PowerPointSmartArtNode[] last = topology.Nodes.Skip(2).ToArray();
                (last[0].Order, last[1].Order) = (last[1].Order, last[0].Order);
                diagram.UpdateTopology(topology.Nodes);
            } else {
                diagram.NodeTexts[1] = "Edited";
            }

            byte[][] current = Layouts(slide);
            Assert.NotEqual(original[index], current[index]);
            Assert.Equal(original.Skip(index + 1), current.Skip(index + 1));
        }

        using var stream = new MemoryStream();
        deck.Save(stream);
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(stream.ToArray()));
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointSlide expected = created.AddSlide();
        foreach (OfficeDiagramKind kind in Kinds) expected.AddSmartArt(kind, new[] { "1", "2", "3", "4" });
        Assert.Equal(Layouts(expected).Select(Markup), Layouts(reopened.Slides[1]).Select(Markup));
        Assert.Equal(Layouts(deck.Slides[0]), Layouts(reopened.Slides[0]));
        Assert.Empty(reopened.ValidateWithSchema());
    }

    [Theory]
    [InlineData("slide")]
    [InlineData("import")]
    [InlineData("shape")]
    public void EditingADiagramOfVersion41LeavesItsCopyAsItIs(string copied) {
        using PowerPointDocument source = PowerPointDocument.Load(Fixture);
        using PowerPointDocument target = PowerPointDocument.Create();
        (PowerPointSmartArt diagram, PowerPointSmartArt copy, PowerPointSlide owner, PowerPointSlide copyOwner) = Copy();
        byte[] before = Layout(copyOwner, copy);

        diagram.NodeTexts[1] = "Edited";

        Assert.NotEqual(before, Layout(owner, diagram));
        Assert.Equal(before, Layout(copyOwner, copy));
        Assert.Equal("Process 2", copy.NodeTexts[1]);

        (PowerPointSmartArt, PowerPointSmartArt, PowerPointSlide, PowerPointSlide) Copy() {
            PowerPointSlide first = source.Slides[1], second = first;
            if (copied == "slide") second = source.DuplicateSlide(1);
            if (copied == "import") {
                first = target.ImportSlide(source, 1);
                second = target.ImportSlide(source, 1);
            }
            PowerPointSmartArt original = first.SmartArts[0];
            return (original, copied == "shape" ? (PowerPointSmartArt)original.Duplicate() : second.SmartArts[0], first, second);
        }
    }

    /// <summary>The layout parts in the order of the diagrams.</summary>
    private static byte[][] Layouts(PowerPointSlide slide) => slide.SmartArts.Select(diagram => Layout(slide, diagram)).ToArray();

    private static byte[] Layout(PowerPointSlide slide, PowerPointSmartArt diagram) {
        string id = diagram.XmlElement.ContentDescendants(OfficeXmlNamespaces.Diagram, "relIds").Single()
            .Attribute(OfficeXmlNamespaces.Relationships, "lo")!;
        return slide.PartRef.RelatedPartsById(PowerPointSmartArt.DiagramLayoutRelationshipType).Single(part => part.Key == id).Value.ReadBytes();
    }

    private static string Markup(byte[] layout) =>
        System.Xml.Linq.XElement.Load(new MemoryStream(layout)).ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
}
