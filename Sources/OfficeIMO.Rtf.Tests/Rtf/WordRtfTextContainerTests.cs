using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class WordRtfTextContainerTests {
    [Fact]
    public void ToRtf_KeepsTheTextOfEveryContainer() {
        using var stream = new MemoryStream(WordTextContainers.Create());
        using WordDocument document = WordDocument.Load(stream);
        OfficeConversionReport? report = null;

        string rtf = document.ToRtf(new WordRtfExportOptions { OnReport = value => report = value }).ToRtf();

        Assert.Empty(WordTextContainers.Missing(rtf));
        Assert.Contains(report!.Diagnostics, item => item.Code == "WordRtfStoryTablesFlattened");
    }
}
