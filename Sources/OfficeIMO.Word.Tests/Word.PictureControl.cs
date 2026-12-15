using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_AddingPictureControl() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithPictureControl.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
                var pc = document.AddParagraph().AddPictureControl(imagePath, OfficeLength.Pixels(100), OfficeLength.Pixels(100), "PC", "PCTag");

                Assert.Single(document.PictureControls);
                Assert.Equal("PC", pc.Alias);
                Assert.Equal("PCTag", pc.Tag);

                document.Save();
                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.PictureControls);
                var pic = document.GetContentControl<WordPictureControl>("PC", WordContentControlFormKey.Alias);
                Assert.NotNull(pic);
                Assert.Equal("PCTag", document.GetContentControl<WordPictureControl>("PCTag", WordContentControlFormKey.Tag)?.Tag);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.PictureControls[0].Remove();
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.PictureControls);
            }
        }
    }
}
