using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public sealed class PowerPointShapeHyperlinkTests {
    [Fact]
    public void Shape_internal_slide_hyperlink_can_be_assigned_from_its_getter() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide source = presentation.AddSlide();
        PowerPointTextBox shape = source.AddTextBox("Open target");
        PowerPointSlide target = presentation.AddSlide();

        shape.Hyperlink(target, "Target slide");
        Uri fragment = Assert.IsType<Uri>(shape.Hyperlink);
        shape.Hyperlink = fragment;

        Assert.Equal("#slide-2", shape.Hyperlink!.OriginalString);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void Text_run_internal_slide_hyperlink_can_be_assigned_from_its_getter() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide source = presentation.AddSlide();
        PowerPointTextRun run = source.AddTextBox("Open target")
            .Paragraphs.Single().Runs.Single();
        PowerPointSlide target = presentation.AddSlide();

        run.Hyperlink(target, "Target slide");
        Uri fragment = Assert.IsType<Uri>(run.Hyperlink);
        run.Hyperlink = fragment;

        Assert.Equal("#slide-2", run.Hyperlink!.OriginalString);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void Fluent_hyperlink_with_null_uri_clears_shape_and_run_links() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox shape = slide.AddTextBox("Linked");
        PowerPointTextRun run = shape.Paragraphs.Single().Runs.Single();
        shape.Hyperlink(new Uri("https://example.test/shape"));
        run.Hyperlink(new Uri("https://example.test/run"));
        Uri? none = null;

        Assert.Same(shape, shape.Hyperlink(none));
        Assert.Same(run, run.Hyperlink(none));

        Assert.Null(shape.Hyperlink);
        Assert.Null(run.Hyperlink);
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Fact]
    public void Replacing_or_clearing_click_link_preserves_relationship_used_by_hover_link() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox shape = slide.AddTextBox("Linked");
        shape.Hyperlink(new Uri("https://example.test/shared"));
        P.NonVisualDrawingProperties properties = PowerPointPackageFixture.ReadShapeMarkup(shape)
            .NonVisualShapeProperties!.NonVisualDrawingProperties!;
        A.HyperlinkOnClick click = properties.GetFirstChild<A.HyperlinkOnClick>()!;
        string sharedRelationshipId = click.Id!.Value!;
        PowerPointPackageFixture.AppendShapeAction(shape, new A.HyperlinkOnHover { Id = sharedRelationshipId });

        shape.Hyperlink(new Uri("https://example.test/replacement"));

        PowerPointPackageFixture.InspectSlide(slide, savedPart =>
            Assert.Contains(savedPart.HyperlinkRelationships,
                relationship => relationship.Id == sharedRelationshipId));
        properties = PowerPointPackageFixture.ReadShapeMarkup(shape).NonVisualShapeProperties!.NonVisualDrawingProperties!;
        Assert.Equal(sharedRelationshipId,
            properties.GetFirstChild<A.HyperlinkOnHover>()!.Id!.Value);
        string replacementRelationshipId = properties
            .GetFirstChild<A.HyperlinkOnClick>()!.Id!.Value!;
        Assert.NotEqual(sharedRelationshipId, replacementRelationshipId);

        shape.ClearHyperlink();

        PowerPointPackageFixture.InspectSlide(slide, savedPart =>
            Assert.Contains(savedPart.HyperlinkRelationships,
                relationship => relationship.Id == sharedRelationshipId));
        PowerPointPackageFixture.InspectSlide(slide, savedPart =>
            Assert.DoesNotContain(savedPart.HyperlinkRelationships,
                relationship => relationship.Id == replacementRelationshipId));
        Assert.Empty(presentation.ValidateWithSchema());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Replacing_or_clearing_internal_slide_hyperlinks_removes_unused_part_relationships(
        bool replaceWithExternalLink) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide source = presentation.AddSlide();
        PowerPointTextBox shape = source.AddTextBox("Linked");
        PowerPointSlide target = presentation.AddSlide();
        shape.Hyperlink(target);
        P.NonVisualDrawingProperties properties = PowerPointPackageFixture.ReadShapeMarkup(shape)
            .NonVisualShapeProperties!.NonVisualDrawingProperties!;
        string relationshipId = properties
            .GetFirstChild<A.HyperlinkOnClick>()!.Id!.Value!;
        Assert.True(source.PartRef.TryGetRelationship(relationshipId, out var linkedPart));
        Assert.Equal(target.PartRef.Name, linkedPart.TargetPart.Name);

        if (replaceWithExternalLink) {
            shape.Hyperlink(new Uri("https://example.test/replacement"));
        } else {
            shape.ClearHyperlink();
        }

        Assert.False(source.PartRef.TryGetRelationship(relationshipId, out _));
        PowerPointPackageFixture.InspectSlide(source, savedPart =>
            Assert.DoesNotContain(savedPart.Parts,
                pair => pair.RelationshipId == relationshipId));
        Assert.Empty(presentation.ValidateWithSchema());
    }
}
