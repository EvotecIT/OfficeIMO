using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.Tests.Pdf;
using OpenMcdf;
using CfbVersion = OpenMcdf.Version;
using Xunit;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointOleObjectRoundTripTests {
    [Fact]
    public void Embedded_object_keeps_preview_program_id_and_updated_payload_through_pptx() {
        byte[] first = CreateStorage("first payload");
        byte[] second = CreateStorage("second payload");
        byte[] red = PdfPngTestImages.CreateRgbPng(255, 0, 0);
        byte[] blue = PdfPngTestImages.CreateRgbPng(0, 0, 255);
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointEmbeddedObject ole = presentation.AddSlide().AddEmbeddedObject(new MemoryStream(first), "Package");
            // PowerPoint shows an empty frame for an object without a picture, so a new one has a drawn one.
            Assert.NotNull(ole.PreviewImage);
            byte[] preview = (byte[])red.Clone();
            ole.PreviewImage(preview, OfficeImageFormat.Png);
            // The presentation keeps its own copy of the picture.
            preview[preview.Length - 1] ^= 0xFF;
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointEmbeddedObject ole = reopened.Slides[0].Shapes.OfType<PowerPointEmbeddedObject>().Single();
            Assert.Equal("Package", ole.ProgId);
            Assert.True(ole.IsEmbedded);
            Assert.Equal(first, ole.ToBytes());
            Assert.Equal(red, ole.PreviewImage);

            ole.ProgId = "Excel.Sheet.12";
            ole.ReplaceData(second);
            ole.PreviewImage(blue, OfficeImageFormat.Png);
            reopened.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointEmbeddedObject ole = reopened.Slides[0].Shapes.OfType<PowerPointEmbeddedObject>().Single();
            Assert.Equal("Excel.Sheet.12", ole.ProgId);
            Assert.Equal(second, ole.ToBytes());
            Assert.Equal(blue, ole.PreviewImage);
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        SlidePart slide = oracle.PresentationPart!.SlideParts.Single();
        Assert.Single(slide.EmbeddedObjectParts);
        // The replaced preview went with nothing else using it.
        Assert.Single(slide.ImageParts);
        P.OleObject element = slide.Slide.Descendants<P.OleObject>().Single();
        Assert.Equal("Excel.Sheet.12", element.ProgId!.Value);
        Assert.NotNull(element.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Embed);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Objects_written_by_PowerPoint_are_listed_drawn_and_edited(bool alternateContent) {
        byte[] payload = CreateStorage("payload");
        byte[] red = PdfPngTestImages.CreateRgbPng(255, 0, 0);
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointEmbeddedObject ole = presentation.AddSlide().AddEmbeddedObject(new MemoryStream(payload), "Package");
            (ole.Left, ole.Top, ole.Width, ole.Height) = (OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(200));
            ole.PreviewImage(red, OfficeImageFormat.Png);
            presentation.Save();
        }
        RewriteAsPowerPointDoes(stream, alternateContent);

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointSlide slide = reopened.Slides[0];
            PowerPointEmbeddedObject ole = Assert.Single(slide.EmbeddedObjects);
            Assert.True(ole.IsEmbedded);
            Assert.Equal(payload, ole.ToBytes());
            Assert.Equal(red, ole.PreviewImage);
            OfficeDrawingImage drawn = Assert.Single(slide.CreateVisualSnapshot().Drawing.Elements.OfType<OfficeDrawingImage>());
            Assert.Equal(100D, drawn.Projection.X, 1);
            Assert.Equal(200D, drawn.Projection.Width, 1);

            Assert.Equal(red, Assert.IsType<PowerPointEmbeddedObject>(ole.Duplicate()).PreviewImage);
            Assert.Equal(2, slide.CreateVisualSnapshot().Drawing.Elements.OfType<OfficeDrawingImage>().Count());
            Assert.All(reopened.DuplicateSlide(0).EmbeddedObjects, item => Assert.Equal(red, item.PreviewImage));
            ole.ProgId = "Excel.Sheet.12";
            Assert.Empty(reopened.ValidateWithSchema());
            reopened.Save();
        }

        stream.Position = 0;
        using PresentationDocument oracle = PresentationDocument.Open(stream, false);
        SlidePart part = (SlidePart)oracle.PresentationPart!.GetPartById(oracle.PresentationPart.Presentation.SlideIdList!.Elements<P.SlideId>().First().RelationshipId!);
        // The edited object has one description left, so no reader sees the old program.
        Assert.Single(part.Slide.Descendants<P.OleObject>(), item => item.ProgId!.Value == "Excel.Sheet.12");
        Assert.Equal(2, part.EmbeddedPackageParts.Count());
    }

    [Fact]
    public void Duplicate_of_a_linked_object_keeps_the_link() {
        var source = new Uri("file:///C:/Data/Book.xlsx");
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddLinkedObject(source, "Excel.Sheet.12").Duplicate();

        Assert.Equal(2, slide.EmbeddedObjects.Count(item => item.IsLinked && item.LinkUri == source));
        Assert.Empty(presentation.ValidateWithSchema());
    }

    // PowerPoint 2010 and later write an object twice, with the picture in the second copy. Older files keep the
    // picture in the VML drawing. Office documents are related as packages.
    private static void RewriteAsPowerPointDoes(MemoryStream stream, bool alternateContent) {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        ZipArchiveEntry slideEntry = archive.Entries.Single(item => item.FullName.StartsWith("ppt/slides/slide", StringComparison.Ordinal));
        ZipArchiveEntry relationsEntry = archive.Entries.Single(item => item.FullName.StartsWith("ppt/slides/_rels/slide", StringComparison.Ordinal));
        XDocument slide = ReadXml(slideEntry), relations = ReadXml(relationsEntry);
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XElement ole = slide.Descendants(p + "oleObj").Single();
        XElement picture = ole.Element(p + "pic")!;
        string imageId = picture.Descendants(a + "blip").Single().Attribute(r + "embed")!.Value;
        var withShape = new XElement(ole);
        withShape.Element(p + "pic")!.Remove();
        withShape.SetAttributeValue("spid", "_x0000_s1026");
        ole.ReplaceWith(alternateContent
            ? new XElement(mc + "AlternateContent", new XElement(mc + "Choice", new XAttribute(XNamespace.Xmlns + "v", "urn:schemas-microsoft-com:vml"),
                new XAttribute("Requires", "v"), withShape), new XElement(mc + "Fallback", new XElement(ole)))
            : withShape);

        XElement[] edges = relations.Root!.Elements().ToArray();
        XElement image = edges.Single(item => item.Attribute("Id")!.Value == imageId);
        XElement payload = edges.Single(item => item.Attribute("Type")!.Value.EndsWith("/oleObject", StringComparison.Ordinal));
        payload.SetAttributeValue("Type", r.NamespaceName + "/package");
        if (!alternateContent) {
            var drawingRelations = new XDocument(new XElement(relations.Root.Name, new XElement(image)));
            image.SetAttributeValue("Type", r.NamespaceName + "/vmlDrawing");
            image.SetAttributeValue("Target", "../drawings/vmlDrawing1.vml");
            using (var writer = new StreamWriter(archive.CreateEntry("ppt/drawings/vmlDrawing1.vml").Open()))
                writer.Write("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\">" +
                    "<v:shape id=\"Object 1\" o:spid=\"_x0000_s1026\"><v:imagedata o:relid=\"" + imageId + "\"/></v:shape></xml>");
            WriteXml(archive, "ppt/drawings/_rels/vmlDrawing1.vml.rels", drawingRelations);
            ZipArchiveEntry typesEntry = archive.GetEntry("[Content_Types].xml")!;
            XDocument types = ReadXml(typesEntry);
            types.Root!.AddFirst(new XElement(types.Root.Name.Namespace + "Default", new XAttribute("Extension", "vml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.vmlDrawing")));
            typesEntry.Delete();
            WriteXml(archive, "[Content_Types].xml", types);
        }
        string slideName = slideEntry.FullName, relationsName = relationsEntry.FullName;
        slideEntry.Delete();
        relationsEntry.Delete();
        WriteXml(archive, slideName, slide);
        WriteXml(archive, relationsName, relations);
    }

    private static XDocument ReadXml(ZipArchiveEntry entry) {
        using Stream source = entry.Open();
        return XDocument.Load(source);
    }

    private static void WriteXml(ZipArchive archive, string name, XDocument document) {
        using Stream target = archive.CreateEntry(name).Open();
        document.Save(target);
    }

    private static byte[] CreateStorage(string contents) {
        using var output = new MemoryStream();
        using (RootStorage root = RootStorage.Create(output, CfbVersion.V3, StorageModeFlags.LeaveOpen)) {
            byte[] bytes = System.Text.Encoding.UTF8.GetBytes(contents);
            using CfbStream native = root.CreateStream("\u0001Ole10Native");
            native.Write(bytes, 0, bytes.Length);
        }
        return output.ToArray();
    }
}
