using System.IO.Compression;
using System.Text;
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Word;
using OfficeIMO.Markdown;
using OfficeIMO.Workflows;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class OfficeConversionSynchronousStreamTests {
    [Fact]
    public void NotebookWritesWordWithoutAsyncIO() {
        using var notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell("# Notebook");
        using var output = new SynchronousStream();
        notebook.SaveAsWord(output);
        AssertPart(output, "word/document.xml");
    }

    [Fact]
    public void OutlineWritesSlidesWithoutAsyncIO() {
        using var output = new SynchronousStream();
        MarkdownDocument.Parse("# Slides\n\n- Item").SaveAsPowerPoint(output);
        AssertPart(output, "ppt/slides/slide1.xml");
    }

    [Fact]
    public void ConverterUsesSynchronousInputAndOutputAndRestoresPosition() {
        using var source = new SynchronousStream();
        source.Write(Encoding.UTF8.GetBytes("# Greeting"));
        long position = source.Position;
        using var destination = new SynchronousStream();
        OfficeConverter.Convert(source, OfficeDocumentFormat.Markdown, destination, OfficeDocumentFormat.Html);
        Assert.Equal(position, source.Position);
        Assert.Contains("Greeting", Encoding.UTF8.GetString(destination.ToArray()), StringComparison.Ordinal);
    }

    [Fact]
    public void FileConversionsUseTheCallersSynchronousStreamInEitherDirection() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-stream-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string markdown = Path.Combine(root, "input.md");
            string html = Path.Combine(root, "output.html");
            File.WriteAllText(markdown, "# Greeting");
            using var source = new SynchronousStream();
            source.Write(File.ReadAllBytes(markdown));
            OfficeConverter.Convert(source, OfficeDocumentFormat.Markdown, html);
            Assert.Contains("Greeting", File.ReadAllText(html), StringComparison.Ordinal);

            using var output = new SynchronousStream();
            OfficeConverter.Convert(markdown, output, OfficeDocumentFormat.Html);
            Assert.Contains("Greeting", Encoding.UTF8.GetString(output.ToArray()), StringComparison.Ordinal);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static void AssertPart(Stream stream, string name) {
        stream.Position = 0;
        using var package = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        Assert.NotNull(package.GetEntry(name));
    }

    private sealed class SynchronousStream : MemoryStream {
        public override Task CopyToAsync(Stream destination, int bufferSize, CancellationToken cancellationToken) =>
            throw new NotSupportedException();
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            throw new NotSupportedException();
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default) =>
            throw new NotSupportedException();
    }
}
