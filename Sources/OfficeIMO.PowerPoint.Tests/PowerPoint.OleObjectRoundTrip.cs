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
            Assert.Null(ole.PreviewImage);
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
            Assert.Equal(first, ole.GetData());
            Assert.Equal(red, ole.PreviewImage);

            ole.ProgId = "Excel.Sheet.12";
            ole.UpdateData(new MemoryStream(second));
            ole.PreviewImage(blue, OfficeImageFormat.Png);
            reopened.Save();
        }

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            PowerPointEmbeddedObject ole = reopened.Slides[0].Shapes.OfType<PowerPointEmbeddedObject>().Single();
            Assert.Equal("Excel.Sheet.12", ole.ProgId);
            Assert.Equal(second, ole.GetData());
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
