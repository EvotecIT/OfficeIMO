using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;

namespace OfficeIMO.Tests;

public sealed class OfficeConversionOutputCancellationTests {
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SynchronousAdapterSavesObserveCancellationDuringCallerStreamWrites(int route) {
        using var cancellation = new CancellationTokenSource();
        using var destination = new CancellingStream(cancellation);
        using var word = WordDocument.Create();
        word.AddParagraph("Caller-owned output cancellation");
        using var markdown = MarkdownDocument.Parse("Caller-owned output cancellation");
        var html = HtmlConversionDocument.Parse("<p>Caller-owned output cancellation</p>");

        Assert.ThrowsAny<OperationCanceledException>(() => {
            switch (route) {
                case 0: word.SaveAsMarkdown(destination, cancellationToken: cancellation.Token); break;
                case 1: markdown.SaveAsWord(destination, cancellationToken: cancellation.Token); break;
                case 2: html.SaveAsMarkdown(destination, cancellationToken: cancellation.Token); break;
            }
        });
        Assert.True(destination.OutputBegan);
        Assert.True(destination.CanWrite);
    }

    [Fact]
    public async Task ConverterFinishesAStreamThatCanSeekOnceItStarted() {
        string text = string.Concat(Enumerable.Repeat("A line of text for the conversion.\n", 10_000));
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(text));
        using var expected = new MemoryStream();
        await OfficeConverter.ConvertAsync(source, OfficeDocumentFormat.Text, expected, OfficeDocumentFormat.Markdown);
        using var cancellation = new CancellationTokenSource();
        using var destination = new SeekableStream(cancellation);
        destination.SetLength(expected.Length + 1000);

        await OfficeConverter.ConvertAsync(source, OfficeDocumentFormat.Text, destination, OfficeDocumentFormat.Markdown,
            cancellationToken: cancellation.Token);

        Assert.True(cancellation.IsCancellationRequested);
        Assert.Equal(expected.ToArray(), destination.ToArray());
    }

    private sealed class SeekableStream(CancellationTokenSource cancellation) : MemoryStream {
        public override void Write(byte[] buffer, int offset, int count) {
            base.Write(buffer, offset, count);
            cancellation.Cancel();
        }

        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            Write(buffer, offset, count);
            return Task.CompletedTask;
        }
    }

    private sealed class CancellingStream(CancellationTokenSource cancellation) : MemoryStream {
        // Saves to a stream that can seek finish once they start.
        public override bool CanSeek => false;
        internal bool OutputBegan { get; private set; }
        public override void Write(byte[] buffer, int offset, int count) {
            base.Write(buffer, offset, count);
            OutputBegan = true;
            cancellation.Cancel();
        }
    }
}
