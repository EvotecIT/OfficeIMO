using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public sealed class WordImageCloneResourcesTests {
    private static readonly byte[] Gif = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
    private const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    [Fact]
    public void Clone_RemapsImageLayerExtensionAcrossStories() {
        using var source = WordDocument.Create();
        _ = source._wordprocessingDocument;
        using var destination = WordDocument.Create();
        var image = source.AddParagraph().AddImage(new MemoryStream(Gif), "source.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20))!;
        var layerPart = source.MainDocumentPartRoot.AddImagePart(ImagePartType.Gif);
        layerPart.FeedData(new MemoryStream(Gif));
        var layer = new OpenXmlUnknownElement("a14", "imgLayer", "http://schemas.microsoft.com/office/drawing/2010/main");
        layer.SetAttribute(new OpenXmlAttribute("r", "embed", RelationshipsNamespace, source.MainDocumentPartRoot.GetIdOfPart(layerPart)));
        image.SdkDrawing().Descendants<A.Blip>().Single().Append(new A.BlipExtensionList(
            new A.BlipExtension(layer) { Uri = "{C183D7F6-7BD8-4E7A-B99F-10C4A6E58B54}" }));
        destination.AddParagraph().AddImage(new MemoryStream(Gif), "existing.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
        var target = destination.Sections[0].PageSetup.Header.AddParagraph();
        image.Clone(target);
        var owner = destination.MainDocumentPartRoot.HeaderParts.Single();
        var copied = target._paragraph.Descendants().Single(item => item.LocalName == "imgLayer");
        string id = copied.GetAttribute("embed", RelationshipsNamespace).Value;
        Assert.IsType<ImagePart>(owner.GetPartById(id));
        using var package = new System.IO.MemoryStream(destination.ToBytes());
        using var reopened = WordDocument.Load(package);
        _ = reopened._wordprocessingDocument;
        var persisted = reopened.MainDocumentPartRoot.HeaderParts.Single();
        Assert.IsType<ImagePart>(persisted.GetPartById(persisted.Header!.Descendants()
            .Single(item => item.LocalName == "imgLayer").GetAttribute("embed", RelationshipsNamespace).Value));
    }

    [Fact]
    public void VmlDescriptionSetter_PersistsAltText() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("Image");
        var part = document.MainDocumentPartRoot.AddImagePart(ImagePartType.Gif);
        part.FeedData(new MemoryStream(Gif));
        paragraph._run!.Append(new W.Picture(new V.Shape(new V.ImageData {
            RelationshipId = document.MainDocumentPartRoot.GetIdOfPart(part) }) {
            Id = "alt-source", Style = "width:15pt;height:15pt"
        }));
        var image = paragraph.Image!;
        image.AltText = "Chart summary";
        Assert.Equal("Chart summary", image.AltText);
        using var package = new System.IO.MemoryStream(document.ToBytes());
        using var reopened = WordDocument.Load(package);
        Assert.Equal("Chart summary", reopened.MainDocumentPartRoot.Document!.Descendants<V.Shape>()
            .Single().GetAttribute("alt", "").Value);
    }

    [Fact]
    public void Clone_RemapsVmlTextureFillAlongsideImageDataAcrossStories() {
        using var source = WordDocument.Create();
        using var destination = WordDocument.Create();
        var paragraph = source.AddParagraph("Textured image");
        var imagePart = source.MainDocumentPartRoot.AddImagePart(ImagePartType.Gif);
        imagePart.FeedData(new MemoryStream(Gif));
        var texturePart = source.MainDocumentPartRoot.AddImagePart(ImagePartType.Gif);
        texturePart.FeedData(new MemoryStream(Gif));
        var fill = new V.Fill();
        fill.SetAttribute(new OpenXmlAttribute("r", "id", RelationshipsNamespace, source.MainDocumentPartRoot.GetIdOfPart(texturePart)));
        paragraph._run!.Append(new W.Picture(new V.Shape(fill,
            new V.ImageData { RelationshipId = source.MainDocumentPartRoot.GetIdOfPart(imagePart) }) {
                Id = "textured", Style = "width:15pt;height:15pt" }));
        var header = destination.Sections[0].PageSetup.Header;
        header.AddParagraph().AddImage(new MemoryStream(Gif), "existing.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
        var target = header.AddParagraph();
        paragraph.Image!.Clone(target);
        var owner = destination.MainDocumentPartRoot.HeaderParts.Single();
        var shape = Assert.Single(target._paragraph.Descendants<V.Shape>());
        var imageId = shape.Descendants<V.ImageData>().Single().RelationshipId!.Value;
        var fillId = shape.Descendants<V.Fill>().Single().GetAttribute("id", RelationshipsNamespace).Value;
        Assert.NotEqual(imageId, fillId);
        Assert.IsType<ImagePart>(owner.GetPartById(imageId));
        Assert.IsType<ImagePart>(owner.GetPartById(fillId));
        using var bytes = new System.IO.MemoryStream(destination.ToBytes());
        using var reopened = WordDocument.Load(bytes);
        var persistedOwner = reopened.MainDocumentPartRoot.HeaderParts.Single();
        var persistedShape = persistedOwner.Header!.Descendants<V.Shape>().Single();
        Assert.IsType<ImagePart>(persistedOwner.GetPartById(
            persistedShape.Descendants<V.Fill>().Single().GetAttribute("id", RelationshipsNamespace).Value));
    }

    [Fact]
    public void Clone_RemapsDrawingClickAndHoverLinksAcrossStories() {
        using var source = WordDocument.Create();
        _ = source._wordprocessingDocument;
        using var destination = WordDocument.Create();
        var image = source.AddParagraph().AddImage(new MemoryStream(Gif), "source.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20))!;
        var click = source.MainDocumentPartRoot.AddHyperlinkRelationship(new Uri("https://example.test/click"), true);
        var hover = source.MainDocumentPartRoot.AddHyperlinkRelationship(new Uri("https://example.test/hover"), true);
        image.SdkDrawing().Descendants<PIC.NonVisualDrawingProperties>().Single().Append(
            new A.HyperlinkOnClick { Id = click.Id }, new A.HyperlinkOnHover { Id = hover.Id });

        destination.AddParagraph().AddImage(new MemoryStream(Gif), "existing.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
        var target = destination.Sections[0].PageSetup.Header.AddParagraph();
        image.Clone(target);
        var owner = destination.MainDocumentPartRoot.HeaderParts.Single();
        var copiedClick = Assert.Single(target._paragraph.Descendants<A.HyperlinkOnClick>());
        var copiedHover = Assert.Single(target._paragraph.Descendants<A.HyperlinkOnHover>());
        Assert.Equal("https://example.test/click", owner.HyperlinkRelationships.Single(item => item.Id == copiedClick.Id!.Value).Uri.ToString());
        Assert.Equal("https://example.test/hover", owner.HyperlinkRelationships.Single(item => item.Id == copiedHover.Id!.Value).Uri.ToString());
        using var package = new System.IO.MemoryStream(destination.ToBytes());
        using var reopened = WordDocument.Load(package);
        _ = reopened._wordprocessingDocument;
        var persisted = reopened.MainDocumentPartRoot.HeaderParts.Single();
        Assert.Equal("https://example.test/click", persisted.HyperlinkRelationships.Single(item =>
            item.Id == persisted.Header!.Descendants<A.HyperlinkOnClick>().Single().Id!.Value).Uri.ToString());
        Assert.Equal("https://example.test/hover", persisted.HyperlinkRelationships.Single(item =>
            item.Id == persisted.Header!.Descendants<A.HyperlinkOnHover>().Single().Id!.Value).Uri.ToString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Clone_AllocatesDrawingIdentifiersAcrossStoriesAndPackages(bool otherDocument) {
        using var source = WordDocument.Create();
        using var destination = WordDocument.Create();
        var image = source.AddParagraph().AddImage(new MemoryStream(Gif), "source.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20))!;
        var targetDocument = otherDocument ? destination : source;
        targetDocument.AddParagraph().AddImage(new MemoryStream(Gif), "existing.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
        var target = targetDocument.Sections[0].PageSetup.Header.AddParagraph();
        image.Clone(target);
        var roots = new OpenXmlElement[] { targetDocument.MainDocumentPartRoot.Document!,
            targetDocument.MainDocumentPartRoot.HeaderParts.Single().Header! };
        var ids = roots.SelectMany(root => root.Descendants<DW.DocProperties>().Select(item => item.Id!.Value)
            .Concat(root.Descendants<PIC.NonVisualDrawingProperties>().Select(item => item.Id!.Value))).ToArray();
        Assert.Equal(ids.Length, ids.Distinct().Count());
    }

    [Fact]
    public void Clone_PreservesReferencedVmlShapeDefinitionDespiteDestinationCollision() {
        using var source = WordDocument.Create();
        using var destination = WordDocument.Create();
        var paragraph = source.AddParagraph("Image");
        var part = source.MainDocumentPartRoot.AddImagePart(ImagePartType.Gif);
        part.FeedData(new MemoryStream(Gif));
        paragraph._run!.Append(new W.Picture(
            new V.Shapetype { Id = "shared-type", CoordinateSize = "21600,21600", EdgePath = "m0,0l21600,21600e" },
            new V.Shape(new V.ImageData { RelationshipId = source.MainDocumentPartRoot.GetIdOfPart(part) }) {
                Id = "source", Type = "#shared-type", Style = "width:15pt;height:15pt" }));
        var header = destination.Sections[0].PageSetup.Header;
        header.AddParagraph("Existing")._run!.Append(new W.Picture(new V.Shapetype { Id = "shared-type", EdgePath = "different" }));
        var target = header.AddParagraph();
        paragraph.Image!.Clone(target);
        var shape = Assert.Single(target._paragraph.Descendants<V.Shape>());
        var definition = Assert.Single(target._paragraph.Descendants<V.Shapetype>());
        Assert.Equal("#" + definition.Id!.Value, shape.Type!.Value);
        Assert.NotEqual("shared-type", definition.Id!.Value);
        Assert.Equal("m0,0l21600,21600e", definition.EdgePath!.Value);
        using var bytes = new System.IO.MemoryStream(destination.ToBytes());
        using var reopened = WordDocument.Load(bytes);
        Assert.Single(reopened.MainDocumentPartRoot.HeaderParts.Single().Header.Descendants<V.Shapetype>(),
            item => item.EdgePath?.Value == "m0,0l21600,21600e");
    }

    [Theory]
    [InlineData("http://schemas.microsoft.com/office/drawing/2016/SVG/main")]
    [InlineData("http://schemas.microsoft.com/office/drawing/2010/main")]
    public void Clone_RemapsSvgExtensionToDestinationImagePart(string svgNamespace) {
        using var source = WordDocument.Create();
        _ = source._wordprocessingDocument;
        using var destination = WordDocument.Create();
        var image = source.AddParagraph().AddImage(new MemoryStream(Gif), "source.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20))!;
        var svgBytes = System.Text.Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='20' height='20'><rect width='20' height='20'/></svg>");
        var svgPart = source.MainDocumentPartRoot.AddImagePart(ImagePartType.Svg);
        svgPart.FeedData(new MemoryStream(svgBytes));
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var extension = new OpenXmlUnknownElement("svg", "svgBlip", svgNamespace);
        extension.SetAttribute(new OpenXmlAttribute("r", "embed", relationships, source.MainDocumentPartRoot.GetIdOfPart(svgPart)));
        image.SdkDrawing().Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Append(
            new DocumentFormat.OpenXml.Drawing.BlipExtensionList(new DocumentFormat.OpenXml.Drawing.BlipExtension(extension) { Uri = "{96DAC541-7B7A-43D3-8B79-8F7C33B92B69}" }));
        var header = destination.Sections[0].PageSetup.Header;
        header.AddParagraph().AddImage(new MemoryStream(Gif), "existing.gif", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
        var target = header.AddParagraph();
        image.Clone(target);
        var owner = destination.MainDocumentPartRoot.HeaderParts.Single();
        var copied = target._paragraph.Descendants().Single(item => item.LocalName == "svgBlip");
        var id = copied.GetAttribute("embed", relationships).Value;
        var copiedPart = Assert.IsType<ImagePart>(owner.GetPartById(id));
        using var bytes = copiedPart.GetStream();
        using var output = new MemoryStream();
        bytes.CopyTo(output);
        Assert.Equal(svgBytes, output.ToArray());
        using var package = new System.IO.MemoryStream(destination.ToBytes());
        using var reopened = WordDocument.Load(package);
        _ = reopened._wordprocessingDocument;
        var persistedOwner = reopened.MainDocumentPartRoot.HeaderParts.Single();
        var persistedSvg = persistedOwner.Header!.Descendants().Single(item => item.LocalName == "svgBlip");
        Assert.Equal("image/svg+xml", Assert.IsType<ImagePart>(
            persistedOwner.GetPartById(persistedSvg.GetAttribute("embed", relationships).Value)).ContentType);
    }
}
