using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;
using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderWordTextContainerTests {
    [Fact]
    public void ReadDocument_KeepsTheTextOfEveryContainer() {
        byte[] package = WordTextContainers.Create();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(package, "containers.docx");

        Assert.Empty(WordTextContainers.Missing(string.Join("\n", result.Blocks.Select(block => block.Text))));
        // Chunks cover the body and notes; the blocks also hold headers and footers.
        Assert.Equal(WordTextContainers.HeaderWords, WordTextContainers.Missing(string.Join("\n", result.Chunks.Select(chunk => chunk.Markdown ?? chunk.Text))));
        foreach (ReaderProjection projection in new[] { ReaderProjection.Text, ReaderProjection.TextAndMetadata }) {
            string text = reader.ReadDocument(package, "containers.docx", new ReaderOptions { Projection = projection }).GetText();
            Assert.Empty(WordTextContainers.Missing(text));
        }
    }
}
