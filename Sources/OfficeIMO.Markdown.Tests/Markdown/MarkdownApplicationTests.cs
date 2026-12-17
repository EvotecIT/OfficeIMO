using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using OfficeIMO.MarkdownRenderer;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public class MarkdownApplicationTests {
    [Fact]
    public void ReaderRetriesFailedPluginWithoutRecursingOrReapplyingSuccessfulCallbacks() {
        var reader = new MarkdownLoadOptions();
        int calls = 0;
        MarkdownRendererPlugin plugin = null!;
        plugin = new MarkdownRendererPlugin("reader",
            new Func<MarkdownFencedCodeBlockRenderer>[] { () => new("demo", new[] { "demo" }, (_, _) => "demo") },
            applyReader: options => {
                options.ApplyPlugin(plugin);
                if (++calls == 1) throw new InvalidOperationException();
            });

        Assert.Throws<InvalidOperationException>(() => reader.ApplyPlugin(plugin));
        Assert.False(reader.HasPlugin(plugin));
        Assert.Same(reader, reader.ApplyPlugin(plugin).ApplyPlugin(plugin));
        Assert.True(reader.HasPlugin(plugin));
        Assert.Equal(2, calls);
        var html = new HtmlMarkdownExportOptions();
        Assert.Same(html, html.ApplyPlugin(plugin).ApplyPlugin(plugin));
        Assert.True(html.HasPlugin(plugin));
    }

    [Fact]
    public void FailedPackCanRetryAtEachLayerWithoutRepeatingCompletedReaderWork() {
        var options = new MarkdownRendererOptions();
        int readerCalls = 0, rendererCalls = 0;
        var pack = new MarkdownRendererFeaturePack("retry", "Retry", _ => {
            if (++rendererCalls == 1) throw new InvalidOperationException();
        }, _ => {
            if (++readerCalls == 1) throw new InvalidOperationException();
        });

        Assert.Throws<InvalidOperationException>(() => options.ApplyFeaturePack(pack));
        Assert.False(options.ReaderOptions.HasFeaturePack(pack));
        Assert.False(options.HasFeaturePack(pack));
        Assert.Throws<InvalidOperationException>(() => options.ApplyFeaturePack(pack));
        Assert.True(options.ReaderOptions.HasFeaturePack(pack));
        Assert.False(options.HasFeaturePack(pack));
        Assert.DoesNotContain(pack.Id, options.AppliedFeaturePackIds);
        Assert.Same(options, options.ApplyFeaturePack(pack).ApplyFeaturePack(pack));
        Assert.True(options.HasFeaturePack(pack));
        Assert.Equal(2, readerCalls);
        Assert.Equal(2, rendererCalls);
    }
}
