using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlWordPaperPresetTests {
    [Theory]
    [InlineData(WordPaperSize.Envelope10, OfficePageOrientation.Landscape, 500, false)]
    [InlineData(WordPaperSize.Tabloid, OfficePageOrientation.Portrait, 1200, true)]
    public void EditableRegionUsesTheConfiguredWordPresetHeight(WordPaperSize preset, OfficePageOrientation orientation,
        int topPixels, bool positioned) {
        string html = "<div style='position:absolute;top:" + topPixels
            + "px;width:120px;height:30px'>Preset region</div>";
        HtmlToWordResult result = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions {
            DefaultPageSize = preset, DefaultOrientation = orientation
        });
        using WordDocument word = result.Value;
        Assert.Equal(preset, word.Sections[0].PageSetup.Size.PaperSize);
        if (positioned) {
            Assert.Single(word.TextBoxes);
        } else {
            Assert.Empty(word.TextBoxes);
            Assert.NotEmpty(word.Find("Preset region", new global::OfficeIMO.OfficeTextSearchOptions { MatchCase = true }).Paragraphs);
            Assert.Contains(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.PlacementSimplified
                && diagnostic.Detail != null && diagnostic.Detail.Contains("maximumPageHeight", StringComparison.Ordinal));
        }
    }
}
