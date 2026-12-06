using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public sealed class PowerPointLegacyFeatureOracleTests {
    [Fact]
    public void EmbeddedMasterLayoutGroupTableAndTransitionAgreeWithPowerPoint() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "ExtendedDesktopLegacy", "FieldGuide.ppt");
        using (var imported = PowerPointDocument.Load(source)) AssertWorkshop(imported);
        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            var result = PowerPointDocument.Convert(source, destination, new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.BestEffort,
                LossPolicy = OfficeConversionLossPolicy.Allow
            });
            using (var converted = PowerPointDocument.Load(destination)) AssertWorkshop(converted);

            using var package = PresentationDocument.Open(destination, false);
            var slide = Assert.Single(package.PresentationPart!.SlideParts);
            var fallback = Assert.Single(slide.Slide!.Descendants<P.Picture>());
            string imageRelationship = fallback.BlipFill!.Blip!.Embed!.Value!;
            var image = Assert.IsType<ImagePart>(slide.GetPartById(imageRelationship));
            using (Stream imageStream = image.GetStream()) Assert.True(imageStream.Length > 0);
            var layout = slide.SlideLayoutPart;
            Assert.NotNull(layout);
            Assert.Equal(P.SlideLayoutValues.Text, layout.SlideLayout!.Type?.Value);
            Assert.Contains(layout.SlideMasterPart!.SlideMaster!.Descendants<A.Text>(), text => text.Text == "Workshop series");
            Assert.Contains(slide.Slide!.Descendants<P.GroupShape>(), shape =>
                shape.Descendants<A.Text>().Select(text => text.Text).SequenceEqual(new[] { "Count", "Verify" }));
        } finally {
            File.Delete(destination);
        }
    }

    private static void AssertWorkshop(PowerPointDocument document) {
        PowerPointSlide slide = Assert.Single(document.Slides);
        Assert.Contains(slide.TextBoxes, box => box.Text == "Field guide");
        Assert.Equal(new[] { "Birch", "Maple" }, Assert.Single(slide.Tables).Rows.SelectMany(row => row.Cells).Select(cell => cell.Text));
        Assert.Equal(PowerPointSlideTransition.FadeThroughBlack, slide.Transition);
        Assert.Equal(6d, slide.TransitionAdvanceAfterSeconds);
    }
}
