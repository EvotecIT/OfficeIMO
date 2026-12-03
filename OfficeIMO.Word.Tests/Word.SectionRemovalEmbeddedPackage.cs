using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void RemoveSection_SectionWithEmbeddedWordDocumentIsRemoved() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("First section");
            document.AddSection();
            document.AddEmbeddedObject(Path.Combine(_directoryDocuments, "BasicDocument.docx"),
                Path.Combine(_directoryDocuments, "SampleExcelIcon.png"));
            document.AddSection();
            document.AddParagraph("Third section");
            bytes = document.ToBytes();
        }

        using WordDocument loaded = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(3, loaded.Sections.Count);
        loaded.Sections[1].RemoveSection();

        Assert.True(loaded.IsSdkDeferred);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(loaded.ToBytes()));
        Assert.Equal(2, reopened.Sections.Count);
        Assert.Equal(new[] { "First section", "Third section" },
            reopened.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0).ToArray());
    }
}
