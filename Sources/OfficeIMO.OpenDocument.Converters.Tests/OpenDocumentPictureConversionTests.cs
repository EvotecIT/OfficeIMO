using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OpenDocumentPictureConversionTests {
    // Six pictures of 20 megapixels in a few kilobytes hold more pixels than a conversion decodes, and the logo is used 300 times.
    [Fact]
    public void EveryPictureOfALongDocumentIsConverted() {
        using WordDocument document = WordDocument.Create();
        using PowerPointDocument deck = PowerPointDocument.Create();
        byte[] logo = OfficePngWriter.Encode(new OfficeRasterImage(4, 4, OfficeColor.Navy));
        PowerPointSlide slide = deck.AddSlide();
        for (int index = 0; index < 300; index++) Add(logo);
        for (int index = 0; index < 6; index++) Add(OfficePngWriter.Encode(new OfficeRasterImage(5000, 4000 + index, OfficeColor.White)));

        AssertConverted(document.ConvertToOdtWithEvidence().Report, 306);
        AssertConverted(deck.ConvertToOdpWithEvidence().Report, 306);

        void Add(byte[] picture) {
            document.AddParagraph().AddImage(picture, OfficeLength.Points(20), OfficeLength.Points(20));
            slide.AddImage(new MemoryStream(picture), OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(20), OfficeLength.Points(20));
        }
    }

    private static void AssertConverted(OdfConversionReport report, int pictures) {
        OdfConversionMapping mapping = Assert.Single(report.Mappings, mapping => mapping.Feature == "images");
        Assert.Equal((OdfConversionMappingStatus.Converted, pictures), (mapping.Status, mapping.Count));
    }
}
