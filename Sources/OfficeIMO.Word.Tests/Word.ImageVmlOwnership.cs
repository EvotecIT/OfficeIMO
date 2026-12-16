using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Tests;

public sealed class WordImageVmlOwnershipTests {
    [Fact]
    public void VmlImageDimensionSettersPersistWithoutChangingOtherStyleDeclarations() {
        using var document = WordDocument.Create();
        string id = WordPartXml.MainPart(document).AddImagePart("image/gif", new MemoryStream(Convert.FromBase64String(
            "R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7")));
        var shape = new V.Shape(new V.ImageData { RelationshipId = id }) {
            Id = "Resizable", Style = "position:absolute;width:15pt;height:15pt;rotation:30"
        };
        var paragraph = document.AddParagraph("Image");
        paragraph.EditRun(run => run.Append(new W.Picture(shape)));
        WordImage image = paragraph.Image!;
        image.Width = OfficeIMO.OfficeLength.Pixels(48);
        image.Height = OfficeIMO.OfficeLength.Pixels(32);
        Assert.Equal(48, (image.Width?.ToPixels()));
        Assert.Equal(32, (image.Height?.ToPixels()));
        Assert.Contains("rotation:30", paragraph.Xml().Descendants<V.Shape>().Single().Style!.Value);
        using var bytes = new System.IO.MemoryStream(document.ToBytes());
        using var reopened = WordDocument.Load(bytes);
        WordImage persisted = reopened.Paragraphs.Single(item => item.IsImage).Image!;
        Assert.Equal(48, (persisted.Width?.ToPixels()));
        Assert.Equal(32, (persisted.Height?.ToPixels()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DrawingMlClone_ResolvesBytesInAnotherStoryOrDocument(bool otherDocument) {
        using var sourceDocument = WordDocument.Create();
        using var destination = WordDocument.Create();
        byte[] expected = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        var source = sourceDocument.AddParagraph().AddImage(new MemoryStream(expected), OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20), new OfficeIMO.Word.WordImageOptions { FileName = "shared.gif" })!;
        var targetDocument = otherDocument ? destination : sourceDocument;
        var target = targetDocument.Sections[0].PageSetup.Header.AddParagraph();
        var clone = source.Clone(target);
        source.Remove();
        Assert.Equal(expected, clone.ToBytes());
        using var bytes = new System.IO.MemoryStream(targetDocument.ToBytes());
        using var reopened = WordDocument.Load(bytes);
        Assert.Equal(expected, reopened.Sections[0].PageSetup.Header.Paragraphs.Single(item => item.IsImage).Image!.ToBytes());
    }
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void VmlClone_PreservesItsShapeAndRelationshipInDestinationStory(bool external, bool otherDocument) {
        using var document = WordDocument.Create();
        using var destination = WordDocument.Create();
        byte[] expected = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        var paragraph = document.AddParagraph("Image");
        var owner = WordPartXml.MainPart(document);
        string id;
        if (external) id = owner.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "https://example.test/shared.gif");
        else id = owner.AddImagePart("image/gif", new MemoryStream(expected));
        paragraph.EditRun(run => run.Append(new W.Picture(new V.Shape(new V.ImageData { RelationshipId = id }) { Id = "Original", Style = "width:15pt;height:15pt" })));
        var targetDocument = otherDocument ? destination : document;
        var target = targetDocument.Sections[0].PageSetup.Header.AddParagraph();
        var clone = paragraph.Image!.Clone(target);
        Assert.Equal(20, (clone.Width?.ToPixels()));
        Assert.Single(target.Xml().Descendants<V.Shape>());
        Assert.Empty(target.Xml().Descendants<W.Drawing>());
        if (external) Assert.Equal("https://example.test/shared.gif", clone.ExternalUri!.AbsoluteUri);
        else Assert.Equal(expected, clone.ToBytes());
        paragraph.Image!.Remove();
        if (external) Assert.NotNull(clone.ExternalUri); else Assert.Equal(expected, clone.ToBytes());
        using var bytes = new System.IO.MemoryStream(targetDocument.ToBytes());
        using var reopened = WordDocument.Load(bytes);
        var persisted = reopened.Sections[0].PageSetup.Header.Paragraphs.Single(item => item.IsImage).Image!;
        if (external) Assert.NotNull(persisted.ExternalUri); else Assert.Equal(expected, persisted.ToBytes());
    }
    [Fact]
    public void ImageRemoval_PreservesClonedDrawingMlOccurrence() {
        using var document = WordDocument.Create();
        byte[] expected = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        var source = document.AddParagraph().AddImage(new MemoryStream(expected), OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20), new OfficeIMO.Word.WordImageOptions { FileName = "shared.gif" })!;
        var clone = source.Clone(document.AddParagraph());
        source.Remove();
        Assert.Equal(expected, clone.ToBytes());
        Assert.NotNull(document.Paragraphs[1].Image);
        clone.Remove();
        Assert.Null(document.Paragraphs[1].Image);
    }
    [Fact]
    public void ImageRemoval_PreservesPartReferencedByVmlFill() {
        using var document = WordDocument.Create();
        byte[] expected = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        var image = document.AddParagraph().AddImage(new MemoryStream(expected), OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20), new OfficeIMO.Word.WordImageOptions { FileName = "shared.gif" })!;
        string id = image.RelationshipId!;
        var fill = new V.Fill();
        fill.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("r", "id",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships", id));
        document.AddParagraph("Texture").EditRun(run => run.Append(new W.Picture(new V.Shape(fill) { Id = "Texture", Style = "width:15pt;height:15pt" })));
        image.Remove();
        Assert.NotNull(WordPartXml.MainPart(document).GetPartById(id));
        using var bytes = new System.IO.MemoryStream(document.ToBytes());
        using var reopened = WordDocument.Load(bytes);
        Assert.Equal(expected, WordPartXml.MainPart(reopened).GetPartById(id)!.ReadBytes());
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ImageRemoval_PreservesOtherOccurrencesOfTheSameRelationship(bool external) {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("Images");
        var owner = WordPartXml.MainPart(document);
        string id;
        byte[] expected = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        if (external) id = owner.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
            "https://example.test/shared.gif");
        else id = owner.AddImagePart("image/gif", new MemoryStream(expected));
        paragraph.EditRun(run => run.Append(new W.Picture(new V.Shape(new V.ImageData { RelationshipId = id }) { Id = "First", Style = "width:15pt;height:15pt" }),
            new W.Picture(new V.Shape(new V.ImageData { RelationshipId = id }) { Id = "Second", Style = "width:15pt;height:15pt" })));
        var first = paragraph.Image!;
        Assert.Equal(20, (first.Width?.ToPixels()));
        first.Remove();
        Assert.Single(paragraph.Xml().Descendants<V.Shape>());
        var second = paragraph.Image!;
        if (external) Assert.Equal("https://example.test/shared.gif", second.ExternalUri!.AbsoluteUri);
        else Assert.Equal(expected, second.ToBytes());
        second.Remove();
        Assert.Empty(paragraph.Xml().Descendants<V.Shape>());
        if (external) Assert.DoesNotContain(WordPartXml.MainPart(document).Relationships, relationship => relationship.IsExternal && relationship.Id == id);
        else Assert.Null(WordPartXml.MainPart(document).GetPartById(id));
    }
}
