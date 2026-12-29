using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains tests for background images.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_SetBackgroundImage() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentBackgroundImage.docx");
            string imagePath = Path.Combine(_directoryWithImages, "BackgroundImage.png");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.Background.Image(imagePath, OfficeLength.Pixels(600), OfficeLength.Pixels(800));

                var background = document.SettingsDocumentRoot.WChild("background");
                Assert.Equal("450pt,600pt", background.Child(WordXml.V, "background").Child(WordXml.V, "fill").Attribute("size"));

                using var imageStream = File.OpenRead(imagePath);
                document.Background.Image(imageStream, OfficeLength.Inches(6.25), OfficeLength.Points(600));
                Assert.True(imageStream.CanRead);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var background = WordPartXml.Document(document).DocumentBackground;
                Assert.NotNull(background);
                var savedFill = Assert.Single(System.Xml.Linq.XElement.Parse(background!.OuterXml)
                    .Descendants(System.Xml.Linq.XName.Get("fill", "urn:schemas-microsoft-com:vml")));
                Assert.Equal("450pt,600pt", savedFill.Attribute("size")?.Value);
            }
        }
    }
}
