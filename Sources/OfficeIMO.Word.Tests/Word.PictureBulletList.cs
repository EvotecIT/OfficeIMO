using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_PictureBulletList_FromFile() {
            var filePath = Path.Combine(_directoryWithFiles, "PictureBulletList.docx");
            using (var document = WordDocument.Create(filePath)) {
                var imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
                var list = document.AddPictureBulletList(imagePath);
                list.AddItem("Item1");
                list.AddItem("Item2");
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var numbering = WordPartXml.Numbering(document);
                Assert.NotNull(numbering);
                NumberingPictureBullet bullet = Assert.Single(numbering!.Elements<NumberingPictureBullet>());
                Assert.Single(document.Lists);

                // Word refuses the file without the bullet mark and shows no picture without a character on the level.
                var shape = Assert.Single(bullet.Descendants<DocumentFormat.OpenXml.Vml.Shape>());
                Assert.True(shape.Bullet!.Value);
                Assert.Equal("#" + Assert.Single(bullet.Descendants<DocumentFormat.OpenXml.Vml.Shapetype>()).Id!.Value, shape.Type!.Value);
                Level level = Assert.Single(numbering.Descendants<Level>(), candidate => candidate.LevelPictureBulletId != null);
                Assert.NotEmpty(level.LevelText!.Val!.Value!);
            }
        }

        [Fact]
        public void Test_PictureBulletList_FromStream() {
            var filePath = Path.Combine(_directoryWithFiles, "PictureBulletListStream.docx");
            using (var document = WordDocument.Create(filePath)) {
                var imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
                using var stream = new FileStream(imagePath, FileMode.Open, FileAccess.Read, FileShare.Read);
                var list = document.AddPictureBulletList(stream);
                list.AddItem("Item1");
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var numbering = WordPartXml.Numbering(document);
                Assert.NotNull(numbering);
                Assert.NotNull(numbering!.Elements<NumberingPictureBullet>().FirstOrDefault());
                Assert.Single(document.Lists);
            }
        }

        [Fact]
        public void Test_PictureBulletList_FromNonSeekableStream() {
            var filePath = Path.Combine(_directoryWithFiles, "PictureBulletListNonSeekableStream.docx");
            using (var document = WordDocument.Create(filePath)) {
                var imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
                using var stream = new NonSeekableReadStream(File.ReadAllBytes(imagePath));
                var list = document.AddPictureBulletList(stream);
                list.AddItem("Item1");
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                var numbering = WordPartXml.Numbering(document);
                Assert.NotNull(numbering);
                Assert.NotNull(numbering!.Elements<NumberingPictureBullet>().FirstOrDefault());
                Assert.Single(document.Lists);
            }
        }
    }
}
