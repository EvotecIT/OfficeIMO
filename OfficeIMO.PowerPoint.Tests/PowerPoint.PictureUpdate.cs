using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointImageUpdate {
        public static IEnumerable<object[]> ImageData => new[] {
            new object[] { "BackgroundImage.png", OfficeImageFormat.Png, "image/png" },
            new object[] { "Kulek.jpg", OfficeImageFormat.Jpeg, "image/jpeg" },
            new object[] { "example.gif", OfficeImageFormat.Gif, "image/gif" },
            new object[] { "snail.bmp", OfficeImageFormat.Bmp, "image/bmp" },
        };

        [Fact]
        public void UpdateImageDropsTheOldVectorSourceOfAnSvgPicture() {
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointImage picture = slide.AddImage(imagePath);
            var blip = slide.SlidePart.Slide!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single();
            var vectorPart = slide.SlidePart.AddImagePart(DocumentFormat.OpenXml.Packaging.ImagePartType.Svg);
            using (var svg = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg'/>"))) vectorPart.FeedData(svg);
            blip.Append(new DocumentFormat.OpenXml.Drawing.BlipExtensionList(new DocumentFormat.OpenXml.Drawing.BlipExtension(
                new DocumentFormat.OpenXml.Office2019.Drawing.SVG.SVGBlip { Embed = slide.SlidePart.GetIdOfPart(vectorPart) }) {
                Uri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
            }));

            picture.UpdateImage(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "Kulek.jpg"));

            using var reopened = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            var part = reopened.PresentationPart!.SlideParts.Single();
            Assert.Empty(part.Slide!.Descendants<DocumentFormat.OpenXml.Office2019.Drawing.SVG.SVGBlip>());
            Assert.Equal("image/jpeg", Assert.Single(part.ImageParts).ContentType);
        }

        [Fact]
        public void SvgPictureStoresPngFallbackBlipAndSvgExtensionLikePowerPoint() {
            byte[] svg = System.Text.Encoding.UTF8.GetBytes(
                "<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20'><rect width='40' height='20' fill='#1F3864'/></svg>");
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointImage picture = presentation.AddSlide().AddImage(new MemoryStream(svg), OfficeImageFormat.Svg,
                OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40));
            Assert.Equal("image/svg+xml", picture.ContentType);

            using var reopened = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
            var part = reopened.PresentationPart!.SlideParts.Single();
            var blip = part.Slide!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single();
            var extension = blip.Descendants<DocumentFormat.OpenXml.Drawing.BlipExtension>().Single();
            Assert.Equal("{96DAC541-7B7A-43D3-8B79-37D633B846F1}", extension.Uri!.Value);
            string vectorId = extension.GetFirstChild<DocumentFormat.OpenXml.Office2019.Drawing.SVG.SVGBlip>()!.Embed!.Value!;
            var fallback = part.GetPartById(blip.Embed!.Value!);
            Assert.Equal("image/png", fallback.ContentType);
            Assert.Equal("image/svg+xml", part.GetPartById(vectorId).ContentType);
            using var png = new MemoryStream();
            using (Stream source = fallback.GetStream()) source.CopyTo(png);
            OfficeImageInfo info = OfficeImageReader.Identify(png.ToArray());
            Assert.Equal((80, 40), (info.Width, info.Height));
        }

        [Theory]
        [MemberData(nameof(ImageData))]
        public void CanAddPictureFromPathWithSharedImageExtensionMapping(string image, OfficeImageFormat expectedType, string expectedContentType) {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", image);
            Assert.Equal(expectedType, PowerPointImageFormatExtensions.FromImagePath(imagePath));

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointImage picture = slide.AddImage(imagePath);

                Assert.Equal(expectedContentType, picture.ContentType);
                Assert.Equal(expectedContentType, picture.MimeType);
                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                PowerPointImage picture = Assert.Single(presentation.Slides.Single().Images);
                Assert.Equal(expectedContentType, picture.ContentType);
                Assert.Equal(expectedContentType, picture.MimeType);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void PowerPointImagePartExtensionsUseSharedDrawingPolicy() {
            Assert.Equal(OfficeImageFormat.Png, OfficeImageFormat.Png.EnsurePowerPointImagePartSupport());
            Assert.Equal(".png", PowerPointPartFactory.GetImageExtension(OfficeImageFormat.Png));
            Assert.Equal(".jpeg", PowerPointPartFactory.GetImageExtension(OfficeImageFormat.Jpeg));
            Assert.Equal(".svg", PowerPointPartFactory.GetImageExtension(OfficeImageFormat.Svg));
            Assert.Equal(".emf", PowerPointPartFactory.GetImageExtension(OfficeImageFormat.Emf));
            Assert.Equal(".jpg", PowerPointPartFactory.GetImageExtension(OfficeImageFormat.Jpeg, @"C:\Temp\photo.JPG"));
        }

        [Fact]
        public void PowerPointImagePartExtensionsRejectUnsupportedWebP() {
            Assert.Throws<NotSupportedException>(() => OfficeImageFormat.Webp.EnsurePowerPointImagePartSupport());
        }

        [Fact]
        public void DanglingPictureRelationshipReturnsNoContentTypeInsteadOfThrowing() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.AddSlide().AddImage(imagePath);
                    presentation.Save();
                }
                using (PresentationDocument package = PresentationDocument.Open(filePath, true)) {
                    DocumentFormat.OpenXml.Presentation.Picture picture = package.PresentationPart!.SlideParts
                        .Single().Slide.Descendants<DocumentFormat.OpenXml.Presentation.Picture>().Single();
                    picture.BlipFill!.Blip!.Embed = "rIdMissingPreview";
                    package.PresentationPart.SlideParts.Single().Slide.Save();
                }

                using PowerPointDocument reopened = PowerPointDocument.Load(filePath);
                PowerPointImage pictureModel = Assert.Single(reopened.Slides.Single().Images);
                Assert.Null(pictureModel.ContentType);
                Assert.Null(pictureModel.MimeType);
            } finally {
                if (File.Exists(filePath)) File.Delete(filePath);
            }
        }

        [Theory]
        [MemberData(nameof(ImageData))]
        public void CanUpdatePicture(string newImage, OfficeImageFormat type, string expectedContentType) {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string originalImage = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
            string newImagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", newImage);

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointImage picture = slide.AddImage(originalImage);
                using FileStream stream = new(newImagePath, FileMode.Open, FileAccess.Read);
                picture.UpdateImage(stream, type);
                Assert.Equal(expectedContentType, picture.ContentType);
                Assert.Equal(expectedContentType, picture.MimeType);
                Assert.False(presentation.IsSdkLoaded);
                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                PowerPointSlide slide = presentation.Slides.Single();
                PowerPointImage picture = slide.Images.First();
                Assert.Equal(expectedContentType, picture.ContentType);
                Assert.Equal(expectedContentType, picture.MimeType);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void ReplacingAGroupPictureUsesThePartThatOwnsThePicture() {
            string firstImage = Path.Combine(AppContext.BaseDirectory, "Images", "BackgroundImage.png");
            string replacement = Path.Combine(AppContext.BaseDirectory, "Images", "Kulek.jpg");
            using var deck = PowerPointDocument.Create();
            PowerPointSlide owner = deck.AddSlide();
            owner.AddImage(firstImage);
            owner.AddTextBox("Group label");
            PowerPointGroupShape group = owner.GroupShapes(owner.Shapes);
            PowerPointSlide other = deck.AddSlide();

            Assert.Single(other.GetGroupImages(group)).UpdateImage(replacement);

            Assert.False(deck.IsSdkLoaded);
            using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
            PowerPointSlide first = reopened.Slides[0];
            PowerPointGroupShape reopenedGroup = Assert.Single(first.Shapes.OfType<PowerPointGroupShape>());
            Assert.Equal(File.ReadAllBytes(replacement), Assert.Single(first.GetGroupImages(reopenedGroup)).GetImageBytes());
            Assert.Empty(reopened.Slides[1].Images);
        }

        [Fact]
        public void UpdatingDuplicatedPictureDoesNotBreakSiblingRelationship() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string originalImage = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
            string replacementImage = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "Kulek.jpg");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointImage original = slide.AddImage(originalImage);
                PowerPointImage duplicate = Assert.IsType<PowerPointImage>(slide.DuplicateShape(original, OfficeIMO.OfficeLength.Emus(250000), OfficeIMO.OfficeLength.Emus(0)));

                using FileStream stream = new(replacementImage, FileMode.Open, FileAccess.Read);
                original.UpdateImage(stream, OfficeImageFormat.Jpeg);

                Assert.Equal("image/jpeg", original.ContentType);
                Assert.Equal("image/png", duplicate.ContentType);
                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                PowerPointImage[] pictures = presentation.Slides.Single().Images.ToArray();
                Assert.Equal(2, pictures.Length);
                Assert.Contains(pictures, picture => picture.ContentType == "image/jpeg");
                Assert.Contains(pictures, picture => picture.ContentType == "image/png");
            }

            File.Delete(filePath);
        }
    }
}
