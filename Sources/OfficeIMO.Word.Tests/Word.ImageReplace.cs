using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void ReplacingAPictureKeepsItsLayoutAndDropsTheOldImage() {
            byte[] replacement = File.ReadAllBytes(Path.Combine(_directoryWithImages, "Kulek.jpg"));
            byte[] saved;
            using (var document = WordDocument.Create()) {
                WordImage image = document.AddParagraph("Logo: ").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                image.Width = OfficeLength.Pixels(120);
                image.Height = OfficeLength.Pixels(60);
                image.AltText = "Company logo";
                image.WrapText = WordImageTextWrapping.Square;
                image.CropTopRatio = 0.1;

                image.ReplaceImage(new MemoryStream(replacement, writable: false), "Kulek.jpg");

                Assert.Equal(replacement, image.ToBytes());
                saved = document.ToBytes();
            }

            using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
                WordImage image = Assert.Single(reloaded.Images);
                Assert.Equal(replacement, image.ToBytes());
                Assert.Equal("image/jpeg", image.ContentType);
                Assert.Equal(120, image.Width!.Value.ToPixels(), 3);
                Assert.Equal(60, image.Height!.Value.ToPixels(), 3);
                Assert.Equal("Company logo", image.AltText);
                Assert.Equal(WordImageTextWrapping.Square, image.WrapText);
                Assert.Equal(0.1, image.CropTopRatio!.Value, 3);
            }

            using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
            ImagePart part = Assert.Single(package.MainDocumentPart!.ImageParts);
            Assert.Equal("image/jpeg", part.ContentType);
        }
    }
}
