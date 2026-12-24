using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class WordOdtTextContainerTests {
    /// <summary>Only the content the report calls out is left out.</summary>
    [Fact]
    public void ToOdt_KeepsTheTextOfEveryContainerItSupports() {
        using var stream = new MemoryStream(WordTextContainers.Create());
        using WordDocument document = WordDocument.Load(stream);

        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(document.ToOdt().ToBytes()));
        string text = string.Concat(new[] { "content.xml", "styles.xml" }.Select(name => {
            using var reader = new StreamReader(package.GetEntry(name)!.Open());
            return reader.ReadToEnd();
        }));

        Assert.Equal(new[] { WordTextContainers.NestedTable, WordTextContainers.Equation, WordTextContainers.HeaderTable },
            WordTextContainers.Missing(text));
    }
}
