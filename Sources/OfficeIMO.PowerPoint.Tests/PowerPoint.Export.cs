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
                    second.AddSmartArt().NodeTexts[0] = "Preview boundary";
                    presentation.Save();

                    OfficeConversionReport report = presentation.ExportSlide(1, path: exportedPath);
                    Assert.Equal(1, report.ItemsWritten);
                    Assert.Equal(exportedPath, report.OutputPath);
                }

                using PowerPointDocument exported = PowerPointDocument.Load(exportedPath);
                Assert.Single(exported.Slides);
                Assert.Contains(exported.Slides[0].TextBoxes, box => box.Text == "Export me");
                PowerPointSmartArt smartArt = Assert.Single(exported.Slides[0].SmartArts);
                Assert.Equal("Preview boundary", smartArt.NodeTexts[0]);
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
        public async Task SlideExportRespectsLimitsAndCancellationBeforeWriting() {
            using var source = PowerPointDocument.Create();
            source.AddSlide().AddTitle("First");
            source.AddSlide().AddTitle("Selected");
            using var stream = new MemoryStream();
            var options = new PowerPointSaveOptions { MaxOutputBytes = 1 };
            Assert.Throws<OfficeLimitExceededException>(() => source.ExportSlide(1, stream: stream, options: options));
            Assert.Equal(0, stream.Length);

            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using var stop = new CancellationTokenSource();
                stop.Cancel();
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                    source.ExportSlideAsync(1, path: path, cancellationToken: stop.Token));
                Assert.False(File.Exists(path));
                var report = await source.ExportSlideAsync(1, stream: stream);
                Assert.Equal(1, report.ItemsWritten);
                Assert.True(stream.CanWrite);
                stream.Position = 0;
                using var reopened = PowerPointDocument.Load(stream);
                Assert.Contains(Assert.Single(reopened.Slides).TextBoxes, box => box.Text == "Selected");
                Assert.Equal(2, source.Slides.Count);
            } finally {
                File.Delete(path);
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
            run.Hyperlink(linkedTarget);
            using var sound = new MemoryStream(new byte[] { 1, 2, 3 });
            run.ClickSound(sound, "Link sound");
            using var destination = new MemoryStream();

            source.ExportSlide(0, destination);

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
