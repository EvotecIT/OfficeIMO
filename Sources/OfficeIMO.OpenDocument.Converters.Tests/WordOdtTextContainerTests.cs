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
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Location == "source-equations");
    }

    [Theory]
    [InlineData(true, "equations")]
    [InlineData(false, "source-equations")]
    public async Task ToOdt_ReportsAHeaderEquationByWhetherItIsWritten(bool includeHeaders, string location) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");
        document.Sections[0].PageSetup.Header.AddParagraph().AddEquation("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>");

        OfficeConversionResult<OdtDocument> result = await document.ToOdtAsync(new WordOdtExportOptions { IncludeHeadersAndFooters = includeHeaders });

        Assert.Equal(new[] { location }, result.Report.Diagnostics.Select(item => item.Location).Where(item => item?.EndsWith("equations") == true));
    }
}
