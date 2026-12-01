using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointVmlSlideCopyTests {
    [Theory]
    [InlineData("duplicate")]
    [InlineData("export")]
    [InlineData("import")]
    public void CopyingASlidePreservesItsVmlDrawingAndImage(string operation) {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        const string vmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";
        const string drawingId = "rIdVml";
        const string imageId = "rIdVmlImage";
        const string drawingName = "/ppt/drawings/vmlDrawing1.vml";
        const string imageName = "/ppt/media/vmlImage.png";
        byte[] drawing = Encoding.UTF8.GetBytes("""
            <xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
              <v:shape id="preview" type="#_x0000_t75">
                <v:imagedata o:relid="rIdVmlImage"/>
              </v:shape>
            </xml>
            """);
        byte[] image = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMQjZ4LAAGWAQ6PaF1cAAAAAElFTkSuQmCC");

        using var authored = PowerPointDocument.Create();
        authored.AddSlide();
        using var fixture = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
        fixture.CreateBinaryPart(drawingName, vmlContentType, drawing);
        fixture.CreateBinaryPart(imageName, "image/png", image);
        fixture.AddRelationship("/ppt/slides/slide1.xml", relationships + "vmlDrawing", drawingName, id: drawingId);
        fixture.AddRelationship(drawingName, relationships + "image", imageName, id: imageId);
        using var fixtureStream = new MemoryStream();
        fixture.Save(fixtureStream);
        fixtureStream.Position = 0;
        using var source = PowerPointDocument.Load(fixtureStream);
        using var destination = PowerPointDocument.Create();
        using var exported = new MemoryStream();
        byte[] saved;
        switch (operation) {
            case "duplicate":
                source.DuplicateSlide(0);
                saved = source.ToBytes();
                break;
            case "export":
                source.ExportSlide(0, exported);
                saved = exported.ToArray();
                break;
            default:
                destination.ImportSlide(source, 0);
                saved = destination.ToBytes();
                break;
        }

        using var reopened = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
        var presentation = reopened.PresentationPart!;
        var slides = presentation.Presentation.SlideIdList!.Elements<DocumentFormat.OpenXml.Presentation.SlideId>().ToArray();
        Assert.Equal(operation == "duplicate" ? 2 : 1, slides.Length);
        var slideId = slides[slides.Length - 1];
        var slide = Assert.IsType<SlidePart>(presentation.GetPartById(slideId.RelationshipId!));
        var vml = Assert.IsType<VmlDrawingPart>(slide.GetPartById(drawingId));
        Assert.Equal(vmlContentType, vml.ContentType);
        Assert.Equal(drawing, ReadBytes(vml));
        var relatedImage = Assert.IsType<ImagePart>(vml.GetPartById(imageId));
        Assert.Equal("image/png", relatedImage.ContentType);
        Assert.Equal(image, ReadBytes(relatedImage));
    }

    private static byte[] ReadBytes(OpenXmlPart part) {
        using Stream source = part.GetStream(FileMode.Open, FileAccess.Read);
        using var output = new MemoryStream();
        source.CopyTo(output);
        return output.ToArray();
    }
}
