using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void AddEmbeddedObject_ReadOnlyDocumentRejectsTheObjectBeforeChangingIt() {
        string filePath = Path.Combine(_directoryWithFiles, "ReadOnlyEmbeddedObjectHost.docx");
        using (WordDocument document = WordDocument.Create(filePath)) {
            document.AddParagraph("Host");
            document.Save();
        }

        using WordDocument readOnly = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        Assert.True(readOnly.IsSdkDeferred);
        WordParagraph host = readOnly.Paragraphs[0];
        Assert.Throws<IOException>(() => host.AddEmbeddedObject(
            Path.Combine(_directoryDocuments, "SampleFileExcel.xlsx"), Path.Combine(_directoryDocuments, "SampleExcelIcon.png")));

        Assert.True(readOnly.IsSdkDeferred);
        Assert.Empty(readOnly.EmbeddedObjects);
    }
}
