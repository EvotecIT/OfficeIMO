using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordToHtmlTextContainerTests {
    [Fact]
    public void ToHtml_KeepsTheTextOfEveryContainer() {
        using var stream = new MemoryStream(WordTextContainers.Create());
        using WordDocument document = WordDocument.Load(stream);

        string html = document.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true });

        Assert.Empty(WordTextContainers.Missing(html));
    }
}
