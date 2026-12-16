using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordHyperlinkRunTests {
    [Fact]
    public void AddedRunsKeepTheirOwnFormattingInsideOneLink() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("See ");
        var link = WordHyperlink.AddHyperlink(paragraph, "the ", new Uri("https://example.com/report?q=1"), new WordHyperlinkOptions { Tooltip = "Report" });
        var strong = link.AddText("full\treport");
        strong.Bold = true;
        var note = link.AddText("now\nplease");
        note.Italic = true;

        using var saved = new MemoryStream(document.ToBytes());
        using var reloaded = WordDocument.Load(saved);
        var loaded = Assert.Single(reloaded.Hyperlinks);
        Assert.Equal(new Uri("https://example.com/report?q=1"), loaded.Uri);
        Assert.Equal("Report", loaded.Tooltip);
        Assert.Equal("the full\treportnow\nplease", loaded.Text);
        Assert.Collection(loaded.Runs,
            run => Assert.Equal(("the ", false, false), (run.Text, run.Bold, run.Italic)),
            run => Assert.Equal(("full\treport", true, false), (run.Text, run.Bold, run.Italic)),
            run => Assert.Equal(("now\nplease", false, true), (run.Text, run.Bold, run.Italic)));
    }
}
