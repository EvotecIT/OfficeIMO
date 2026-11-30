using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.PowerPoint.Tests {
    public class PowerPointLazyShapeLoadingTests {
        [Fact]
        public void LoadedSlidesMaterializeShapesOnlyWhenAccessedOrEdited() {
            byte[] source;
            using (var created = PowerPointDocument.Create(new MemoryStream())) {
                created.AddSlide().AddTextBox("First",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(30));
                created.AddSlide().AddTextBox("Second",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(30));
                PowerPointSlide third = created.AddSlide();
                third.AddTextBox("Third",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(30));
                third.Hide();
                source = created.ToBytes();
            }

            using var presentation = PowerPointDocument.Load(
                new MemoryStream(source, writable: false));
            Assert.All(presentation.Slides,
                slide => Assert.False(HasLoadedSlideXml(slide)));

            Assert.Single(presentation.Slides[0].Shapes);
            Assert.True(HasLoadedSlideXml(presentation.Slides[0]));
            Assert.False(HasLoadedSlideXml(presentation.Slides[1]));
            Assert.False(HasLoadedSlideXml(presentation.Slides[2]));

            presentation.Slides[1].AddTextBox("Reviewed",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(60),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(30));
            Assert.Equal(2, presentation.Slides[1].Shapes.Count);
            Assert.False(HasLoadedSlideXml(presentation.Slides[2]));

            using var output = new MemoryStream();
            presentation.Save(output);
            Assert.Equal("1", presentation.ApplicationProperties.HiddenSlides);
            Assert.False(HasLoadedSlideXml(presentation.Slides[2]));
            output.Position = 0;
            using var reopened = PowerPointDocument.Load(output);
            Assert.Equal(new[] { 1, 2, 1 },
                reopened.Slides.Select(slide => slide.Shapes.Count));
            Assert.True(reopened.Slides[2].Hidden);
            Assert.False(presentation.IsSdkLoaded);
            Assert.False(reopened.IsSdkLoaded);
            using var validated = PresentationDocument.Open(new MemoryStream(output.ToArray(), writable: false), false);
            Assert.Empty(new OpenXmlValidator().Validate(validated));
        }

        [Fact]
        public void SaveStillNormalizesLegacySlideVisibilityMarkup() {
            byte[] source;
            using (var created = PowerPointDocument.Create(new MemoryStream())) {
                created.AddSlide().AddTextBox("Legacy hidden",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(160),global::OfficeIMO.OfficeLength.Points(30));
                source = created.ToBytes();
            }

            using var legacy = new MemoryStream(source.Length + 8192);
            legacy.Write(source, 0, source.Length);
            legacy.Position = 0;
            using (var package = PresentationDocument.Open(legacy, true,
                       new OpenSettings { AutoSave = false })) {
                PresentationPart presentationPart = package.PresentationPart!;
                SlideId slideId = presentationPart.Presentation.SlideIdList!
                    .Elements<SlideId>().Single();
                string relationshipId = slideId.RelationshipId!.Value!;
                SlidePart slidePart = (SlidePart)presentationPart.GetPartById(relationshipId);
                slidePart.Slide!.Show = null;
                slidePart.Slide.Save();
                slideId.SetAttribute(new OpenXmlAttribute("show", string.Empty, "0"));
                presentationPart.Presentation.Save();
            }

            legacy.Position = 0;
            using var presentation = PowerPointDocument.Load(legacy);
            Assert.False(HasLoadedSlideXml(presentation.Slides[0]));
            using var output = new MemoryStream();
            presentation.Save(output);
            Assert.True(HasLoadedSlideXml(presentation.Slides[0]));

            output.Position = 0;
            using var reopened = PresentationDocument.Open(output, false);
            PresentationPart reopenedPart = reopened.PresentationPart!;
            SlideId reopenedId = reopenedPart.Presentation.SlideIdList!
                .Elements<SlideId>().Single();
            Assert.DoesNotContain(reopenedId.GetAttributes(), attribute =>
                attribute.LocalName == "show" && string.IsNullOrEmpty(attribute.NamespaceUri));
            Assert.False(reopenedPart.SlideParts.Single().Slide!.Show!.Value);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void MetadataSaveHonorsConfiguredLimitForUnloadedSlide(bool commentAfterRoot, bool withinCharacterLimit) {
            byte[] source;
            using (var created = PowerPointDocument.Create(new MemoryStream())) {
                created.AddSlide();
                source = created.ToBytes();
            }

            using var packageStream = new MemoryStream(source.Length + 8192);
            packageStream.Write(source, 0, source.Length);
            packageStream.Position = 0;
            using (var package = PresentationDocument.Open(packageStream, true,
                       new OpenSettings { AutoSave = false })) {
                SlidePart slidePart = package.PresentationPart!.SlideParts.Single();
                string slideXml = slidePart.Slide!.OuterXml;
                string content = withinCharacterLimit ? new string('é', 600_000) : new string('x', 1_100_000);
                string comment = "<!--" + content + "-->";
                string xml = commentAfterRoot
                    ? slideXml.Insert(slideXml.IndexOf('>') + 1, comment)
                    : comment + slideXml;
                byte[] bytes = Encoding.UTF8.GetBytes(xml);
                using Stream stream = slidePart.GetStream(FileMode.Create, FileAccess.Write);
                stream.Write(bytes, 0, bytes.Length);
            }

            using var loaded = PowerPointDocument.Load(new MemoryStream(packageStream.ToArray()),
                new PowerPointLoadOptions {
                    OpenSettings = new OfficeOpenXmlLoadSettings { MaxCharactersInPart = 1_048_576 }
                });
            Assert.False(HasLoadedSlideXml(loaded.Slides[0]));
            if (withinCharacterLimit) Assert.NotEmpty(loaded.ToBytes());
            else Assert.Throws<System.Xml.XmlException>(() => loaded.ToBytes());
            Assert.False(loaded.IsSdkLoaded);
        }

        [Fact]
        public void RejectsUnexpectedSlideRootsWithoutOpeningTheSdk() {
            const string partName = "/ppt/slides/slide1.xml";
            using var authored = PowerPointDocument.Create();
            authored.AddSlide().AddTextBox("Slide");
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
            byte[] markup = Encoding.UTF8.GetBytes(
                "<p:cSld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>");
            package.ReplacePart(partName, markup, markup.Length);
            using var fixture = new MemoryStream();
            package.Save(fixture);
            fixture.Position = 0;
            using var presentation = PowerPointDocument.Load(fixture);
            PowerPointSlide slide = Assert.Single(presentation.Slides);

            Assert.Throws<InvalidDataException>(() => _ = slide.Shapes);
            Assert.False(presentation.IsSdkLoaded);
        }

        private static bool HasLoadedSlideXml(PowerPointSlide slide) =>
            slide.OwnerDocument!.ReadablePackage!.GetParsedXml(slide.PackagePartName!) != null;
    }
}
