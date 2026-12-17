using OfficeIMO.Html;

namespace OfficeIMO.Epub.Tests;

public sealed class HtmlEpubWriterTests {
    [Fact]
    public async Task KnownMismatchedPathIsNeverOverwritten() {
        var html = HtmlConversionDocument.Parse("<p>Test</p>");
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        try {
            File.WriteAllText(path, "preserved");
            Assert.Throws<NotSupportedException>(() => html.SaveAsEpub(path));
            await Assert.ThrowsAsync<NotSupportedException>(() => html.SaveAsEpubAsync(path));
            Assert.Equal("preserved", File.ReadAllText(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public async Task BrokenAnchorReportsTheConversionRouteBeforeWriting() {
        var html = HtmlConversionDocument.Parse("<html><head><title>Seas</title></head><body><p><a href='#missing'>Missing page</a></p></body></html>");
        using var stream = new MemoryStream();
        var failure = await Assert.ThrowsAsync<OfficeConversionException>(() => html.SaveAsEpubAsync(stream));
        Assert.Equal("HTML", failure.Report.Source);
        Assert.Equal("EPUB", failure.Report.Target);
        Assert.NotEmpty(failure.Report.Diagnostics);
        Assert.Equal(0, stream.Length);
    }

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
