using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void Test_AddEmbeddedDocument_MissingFile_CleansTemporaryPart() {
        string filePath = Path.Combine(_directoryWithFiles, "MissingFileEmbed.docx");
        using var document = WordDocument.Create(filePath);
        string missingPath = Path.Combine(_directoryWithFiles, "does-not-exist.rtf");

        Assert.Throws<FileNotFoundException>(() => document.AddEmbeddedDocument(missingPath));
        Assert.Empty(WordPartXml.MainPart(document).Parts(WordPackageView.AlternativeFormatRelationshipType));
    }
}
