using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class WordOdtTextContainerTests {
    [Fact]
    public async Task ToOdt_KeepsTheTextOfEveryContainerInOrder() {
        using var stream = new MemoryStream(WordTextContainers.Create());
        using WordDocument document = WordDocument.Load(stream);

        OfficeConversionResult<OdtDocument> result = await document.ToOdtAsync();
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(result.Value.ToBytes()));
        string text = string.Concat(new[] { "content.xml", "styles.xml" }.Select(name => {
            using var reader = new StreamReader(package.GetEntry(name)!.Open());
            return reader.ReadToEnd();
        }));

        Assert.Empty(WordTextContainers.Missing(text));
        Assert.Matches("InCell<.*InNestedTable<.*</table:table>.*AfterNestedTable<", text);
        Assert.Contains(result.Report.Diagnostics, item => item.Location == "equations");
    }
}
