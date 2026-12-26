using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderWordPropertyFieldTests {
    /// <summary>A document imported from DOC keeps reporting its import, although a copy with filled fields is read.</summary>
    [Fact]
    public void ReadDocument_BeforeTheFirstSaveShowsThePropertyValue() {
        using WordDocument document = WordDocument.Load(LegacyDocument());
        string[] warnings = Warnings(document);
        document.Properties.Title = "Quarterly";
        document.AddParagraph("Title: ").AddField(WordFieldType.Title);

        Assert.Contains(document.ReadDocument().Blocks, block => block.Text == "Title: Quarterly");
        Assert.NotEmpty(warnings);
        Assert.Equal(warnings, Warnings(document));
        Assert.Equal("[Document Title]", document.Fields.Last().Text);
    }

    /// <summary>The security report describes the file that was loaded, not the copy that is read.</summary>
    [Fact]
    public void ReadDocument_KeepsTheSecurityReportOfTheLoadedFile() {
        byte[] bytes;
        using (WordDocument created = WordDocument.Create()) {
            created.AddParagraph("Body");
            bytes = created.ToBytes();
        }
        using WordDocument document = WordDocument.Load(new MemoryStream(bytes), new WordLoadOptions { CaptureSourcePackageSecurity = true });
        document.Properties.Title = "Quarterly";
        document.AddParagraph("Title: ").AddField(WordFieldType.Title);

        OfficeDocumentReadResult result = document.ReadDocument(options: new ReaderOptions {
            Inspection = new ReaderInspectionOptions { IncludePackageContent = true }
        });

        Assert.Contains(result.Blocks, block => block.Text == "Title: Quarterly");
        OfficeDocumentMetadataEntry package = Assert.Single(result.Metadata, item =>
            item.Category == OfficeDocumentInspectionCategories.PackageSecurity && item.Name == "Package structure");
        Assert.Equal(bytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture), package.Attributes["packageBytes"]);
        Assert.Equal("source-container", package.Attributes["scope"]);
    }

    private static string[] Warnings(WordDocument document) =>
        document.ReadDocument().Chunks.SelectMany(chunk => chunk.Warnings ?? []).ToArray();

    private static string LegacyDocument() =>
        Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "LegacyDocCorpus", "ComSimpleParagraphs.doc");
}
