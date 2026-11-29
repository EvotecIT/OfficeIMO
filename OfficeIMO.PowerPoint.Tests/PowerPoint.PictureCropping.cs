using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public class PowerPointImageCropping {
        [Fact]
        public void ResetCropKeepsMarkupBeforeTheSourceRectangle() {
            const string part = "ppt/slides/slide1.xml";
            using var deck = PowerPointDocument.Create();
            deck.AddSlide().AddImage(Path.Combine(AppContext.BaseDirectory, "Images", "BackgroundImage.png")).Crop(10, 0, 0, 0);
            byte[] input = PowerPointUnchangedSaveTests.Rewrite(deck.ToBytes(), part, xml =>
                xml.Replace("<a:srcRect", "<!-- crop note --><?producer keep?><a:srcRect"));

            using var edited = PowerPointDocument.Load(new MemoryStream(input));
            Assert.Single(edited.Slides[0].Images).ResetCrop();
            string result = System.Text.Encoding.UTF8.GetString(PowerPointUnchangedSaveTests.ReadParts(edited.ToBytes())[part]);

            Assert.Contains("<!-- crop note --><?producer keep?>", result);
            Assert.DoesNotContain("<a:srcRect", result);
            Assert.False(edited.IsSdkLoaded);
        }

        [Fact]
        public void PictureEffectsKeepExtensionMarkupLastAndIgnoreItsContents() {
            XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
            byte[] input;
            using (var deck = PowerPointDocument.Create(new MemoryStream())) {
                deck.AddSlide().AddImage(imagePath);
                using var fixture = new MemoryStream();
                fixture.Write(deck.ToBytes());
                fixture.Position = 0;
                using (var package = PresentationDocument.Open(fixture, true)) {
                    A.Blip blip = package.PresentationPart!.SlideParts.Single().Slide
                        .Descendants<P.Picture>().Single().BlipFill!.Blip!;
                    var extensions = new A.BlipExtensionList(new A.BlipExtension(
                        new DocumentFormat.OpenXml.OpenXmlUnknownElement("a", "grayscl", drawing.NamespaceName))
                        { Uri = "{4273DF04-9837-4668-A07B-63C98E893631}" });
                    blip.Append(extensions);
                }
                input = fixture.ToArray();
            }

            using var edited = PowerPointDocument.Load(new MemoryStream(input, writable: false));
            PowerPointImage picture = edited.Slides.Single().Images.Single();
            Assert.False(picture.GrayScale);
            picture.GrayScale = true;
            Assert.True(picture.GrayScale);
            Assert.False(edited.IsSdkLoaded);

            using var saved = PresentationDocument.Open(new MemoryStream(edited.ToBytes()), false);
            var blipXml = XElement.Parse(saved.PresentationPart!.SlideParts.Single().Slide
                .Descendants<P.Picture>().Single().BlipFill!.Blip!.OuterXml);
            Assert.Collection(blipXml.Elements(),
                effect => Assert.Equal(drawing + "grayscl", effect.Name),
                extensions => Assert.Equal(drawing + "grayscl",
                    Assert.Single(Assert.Single(extensions.Elements(drawing + "ext")).Elements()).Name));
        }

        [Fact]
        public void CanApplyCropToPicture() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointImage picture = slide.AddImage(imagePath,global::OfficeIMO.OfficeLength.Emus(0),global::OfficeIMO.OfficeLength.Emus(0),global::OfficeIMO.OfficeLength.Emus(2000000),global::OfficeIMO.OfficeLength.Emus(1000000));
                picture.Crop(10, 5, 10, 0);
                presentation.Save();
            }

            using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                var pic = document.PresentationPart!.SlideParts.First().Slide
                    .Descendants<DocumentFormat.OpenXml.Presentation.Picture>()
                    .First();
                var rect = pic.BlipFill?.SourceRectangle;
                Assert.NotNull(rect);
                Assert.Equal(10000, rect!.Left?.Value);
                Assert.Equal(5000, rect.Top?.Value);
                Assert.Equal(10000, rect.Right?.Value);
                Assert.Equal(0, rect.Bottom?.Value);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void FitToBoxWithoutCropAdjustsSize() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointImage picture = slide.AddImage(imagePath,global::OfficeIMO.OfficeLength.Emus(0),global::OfficeIMO.OfficeLength.Emus(0),global::OfficeIMO.OfficeLength.Emus(2000000),global::OfficeIMO.OfficeLength.Emus(2000000));
                picture.Bounds = new PowerPointLayoutBox(OfficeLength.Emus(0), OfficeLength.Emus(0), OfficeLength.Emus(2000000), OfficeLength.Emus(2000000));
                picture.FitToBox(400, 200, crop: false);
                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                PowerPointImage picture = presentation.Slides.Single().Images.First();
                Assert.Equal(0, picture.Left.ToEmus());
                Assert.Equal(500000, picture.Top.ToEmus());
                Assert.Equal(2000000, picture.Width.ToEmus());
                Assert.Equal(1000000, picture.Height.ToEmus());
            }

            using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                var pic = document.PresentationPart!.SlideParts.First().Slide
                    .Descendants<DocumentFormat.OpenXml.Presentation.Picture>()
                    .First();
                Assert.Null(pic.BlipFill?.SourceRectangle);
            }

            File.Delete(filePath);
        }
    }
}
