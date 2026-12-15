using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.IWork;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkEverydayNativeExportTests {
    [Fact]
    public void Keynote_16_matches_Apple_PowerPoint_orientation_for_rotated_images_and_text_boxes() {
        const string fixture = "native-exports/keynote-rotation-v16.0";
        VerifyManifest("keynote-rotation-v16.0.json");
        var source = IWorkSourceDocument.Load(Corpus(fixture + ".key"));
        using var result = source.ConvertToPowerPoint();
        result.Report.RequireCompleteEditableReconstruction();
        using var saved = new MemoryStream();
        result.Value.Save(saved);
        saved.Position = 0;
        using var actual = PresentationDocument.Open(saved, false);
        using var apple = PresentationDocument.Open(Corpus(fixture + ".pptx"), false);

        (int Text, int Image)[] expected = Rotations(apple);
        Assert.Equal(new[] { (330, 330), (30, 30) }, expected);
        Assert.Equal(expected, Rotations(actual));

        static (int, int)[] Rotations(PresentationDocument document) {
            PresentationPart presentation = document.PresentationPart!;
            return presentation.Presentation!.SlideIdList!.Elements<P.SlideId>()
                .Select(slide => ((SlidePart)presentation.GetPartById(slide.RelationshipId!)).Slide!)
                .Select(slide => (
                    ClockwiseDegrees(slide.Descendants<P.Shape>().Single().ShapeProperties?.Transform2D),
                    ClockwiseDegrees(slide.Descendants<P.Picture>().Single().ShapeProperties?.Transform2D)))
                .ToArray();
        }

        static int ClockwiseDegrees(A.Transform2D? transform) {
            int angle = Assert.IsType<int>(transform?.Rotation?.Value);
            Assert.Equal(0, angle % 60_000);
            return (angle / 60_000 % 360 + 360) % 360;
        }
    }
}
