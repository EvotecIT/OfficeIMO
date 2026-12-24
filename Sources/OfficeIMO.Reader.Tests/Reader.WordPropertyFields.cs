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

    private static string[] Warnings(WordDocument document) =>
        document.ReadDocument().Chunks.SelectMany(chunk => chunk.Warnings ?? []).ToArray();

    private static string LegacyDocument() =>
        Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "LegacyDocCorpus", "ComSimpleParagraphs.doc");
}
