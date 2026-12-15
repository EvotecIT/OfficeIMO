using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_ListHelpers() {
            var filePath = Path.Combine(_directoryWithFiles, "ListHelpers.docx");
            using (var document = WordDocument.Create(filePath)) {
                var bullet = document.AddList(WordListStyle.Bulleted);
                bullet.AddItem("One");

                var numbered = document.AddList(WordListStyle.Numbered);
                numbered.AddItem("First");
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Lists.Count);
                Assert.Equal("One", document.Lists[0].ListItems[0].Text);
                Assert.Equal("First", document.Lists[1].ListItems[0].Text);
            }
        }
    }
}
