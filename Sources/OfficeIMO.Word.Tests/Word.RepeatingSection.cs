using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains tests for repeating sections.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_AddingRepeatingSection() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithRepeatingSection.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                var rs = document.AddParagraph().AddRepeatingSection("Section", "RS", "RSTag");

                Assert.Single(document.RepeatingSections);
                Assert.Equal("RS", rs.Alias);
                Assert.Equal("RSTag", rs.Tag);

                document.Save();
                Assert.False(HasUnexpectedElements(document), "Document has unexpected elements. Order of elements matters!");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Single(document.RepeatingSections);
                var control = document.GetContentControl<WordRepeatingSection>("RS", WordContentControlFormKey.Alias);
                Assert.NotNull(control);
                Assert.Equal("RSTag", document.GetContentControl<WordRepeatingSection>("RSTag", WordContentControlFormKey.Tag)?.Tag);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.RepeatingSections[0].Remove();
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Empty(document.RepeatingSections);
            }
        }
    }
}
