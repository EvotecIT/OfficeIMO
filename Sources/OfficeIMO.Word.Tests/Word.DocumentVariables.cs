using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_DocumentVariables() {
            string filePath = Path.Combine(_directoryWithFiles, "DocumentWithVariables.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.SetDocumentVariable("TestVar", "Value1");
                document.SetDocumentVariable("AnotherVar", "123");
                Assert.True(document.DocumentVariables["TestVar"] == "Value1");
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.DocumentVariables["AnotherVar"] == "123");
                document.SetDocumentVariable("TestVar", "Updated");
                document.RemoveDocumentVariable("AnotherVar");
                Assert.True(document.HasDocumentVariables);
                document.Save();
            }
            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.DocumentVariables["TestVar"] == "Updated");
                Assert.False(document.DocumentVariables.ContainsKey("AnotherVar"));
                document.RemoveDocumentVariable(document.DocumentVariables.Keys.First());
                Assert.False(document.HasDocumentVariables);
                document.Save();
            }
        }
    }
}
