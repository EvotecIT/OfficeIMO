using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public class PowerPointExportTests {
        [Fact]
        public void CanExportSingleSlideAsStandalonePresentation() {
            string filePath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string exportedPath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide first = presentation.AddSlide();
                    first.AddTitle("Keep me");
                    PowerPointSlide second = presentation.AddSlide();
                    second.AddTitle("Export me");
                    second.AddSmartArt().SetNodeText(0, "Preview boundary");
                    presentation.Save();

                    presentation.ExportSlide(1, exportedPath);
                    Assert.False(presentation.IsSdkLoaded);
                }

                using PowerPointDocument exported = PowerPointDocument.Load(exportedPath);
                Assert.Single(exported.Slides);
                Assert.Contains(exported.Slides[0].TextBoxes, box => box.Text == "Export me");
                PowerPointSmartArt smartArt = Assert.Single(exported.Slides[0].SmartArts);
                Assert.Equal("Preview boundary", smartArt.GetNodeText(0));
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
                if (File.Exists(exportedPath)) {
                    File.Delete(exportedPath);
                }
            }
        }

        [Fact]
        public void ExportSlide_OmitsInternallyLinkedTargetSlides() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide exportedSource = source.AddSlide();
            PowerPointTextRun run = exportedSource.AddTextBox("Target")
                .Paragraphs.Single().Runs.Single();
            PowerPointSlide linkedTarget = source.AddSlide();
            linkedTarget.AddTitle("Do not export");
            run.SetHyperlink(linkedTarget);
            using var sound = new MemoryStream(new byte[] { 1, 2, 3 });
            run.SetClickSound(sound, "Link sound");
            using var destination = new MemoryStream();

            source.ExportSlide(0, destination);

            Assert.False(source.IsSdkLoaded);
            destination.Position = 0;
            using PowerPointDocument exported =
                PowerPointDocument.Load(destination);
            Assert.Single(exported.Slides);
            using PresentationDocument saved = PresentationDocument.Open(new MemoryStream(destination.ToArray()), false);
            SlidePart slide = Assert.Single(saved.PresentationPart!.SlideParts);
            Assert.Empty(slide.Slide!.Descendants<A.HyperlinkOnClick>());
            Assert.Empty(saved.DataParts);
            Assert.Empty(new OpenXmlValidator().Validate(saved));
        }
    }
}
