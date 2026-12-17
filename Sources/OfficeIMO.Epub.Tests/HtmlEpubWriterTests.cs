using OfficeIMO.Html;

namespace OfficeIMO.Epub.Tests;

public sealed class HtmlEpubWriterTests {
    [Fact]
    public async Task DirectWritersProduceReadableBooksAndReportThroughTheirReturnValue() {
        HtmlConversionDocument html = HtmlConversionDocument.Parse("<html><head><title>Seas</title></head><body><h1>Tides</h1><p>High water.</p></body></html>");
        var options = new EpubManuscriptOptions {
            Title = "Seas", Language = "en", OnReport = _ => throw new InvalidOperationException("Unexpected callback")
        };
        using var stream = new MemoryStream();
        var report = await html.SaveAsEpubAsync(stream, options);
        Assert.Equal("HTML", report.Source);
        Assert.Equal("EPUB", report.Target);
        stream.Position = 0;
        Assert.Contains(EpubDocument.Load(stream).Chapters, chapter => chapter.Text.Contains("High water"));

        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".epub");
        try {
            Assert.Equal(path, html.SaveAsEpub(path, options).OutputPath);
            Assert.Contains(EpubDocument.Load(path).Chapters, chapter => chapter.Text.Contains("High water"));
        } finally {
            File.Delete(path);
        }
    }
}
