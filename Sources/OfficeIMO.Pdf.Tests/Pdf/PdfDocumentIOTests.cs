using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDocumentIOTests {
    [Fact]
    public async Task LoadAsync_ReadsCompleteCallerStreamAndRestoresPosition() {
        byte[] bytes = BuildDocument("Async load").ToBytes();
        using var stream = new MemoryStream(bytes);
        stream.Position = Math.Min(10, stream.Length);

        PdfDocument document = await PdfDocument.LoadAsync(stream);

        Assert.Equal(Math.Min(10, stream.Length), stream.Position);
        Assert.Equal(1, PdfInspector.Inspect(document.ToBytes()).PageCount);
        stream.ReadByte();
    }

    [Fact]
    public async Task LoadAsync_HonorsPreCanceledTokenAndRestoresPosition() {
        using var stream = new MemoryStream(BuildDocument("Canceled load").ToBytes());
        stream.Position = 7;
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            PdfDocument.LoadAsync(stream, cancellationToken: cancellation.Token));

        Assert.Equal(7, stream.Position);
    }

    [Fact]
    public void Save_WritesPdfToWritableStream() {
        using var stream = new MemoryStream();

        BuildDocument("Stream save").Save(stream);
        Assert.True(stream.Length > 0);

        stream.Position = 0;
        PdfDocumentInfo info = PdfInspector.Inspect(stream);

        Assert.Equal(1, info.PageCount);
        Assert.Equal("Stream save", info.Properties.Title);
    }

    [Fact]
    public void Save_DirectStreamOutputMatchesByteArrayAssemblyAndOverwritesDestination() {
        PdfDocument document = BuildDocument("Direct stream parity");
        byte[] expected = document.ToBytes();
        using var stream = new MemoryStream(new byte[expected.Length + 500]);

        document.Save(stream);

        Assert.Equal(expected.LongLength, stream.Length);
        Assert.Equal(0, stream.Position);
        Assert.Equal(expected, stream.ToArray());
    }

    [Fact]
    public void TrySave_PreservesExistingSeekableStreamWhenLayoutValidationFails() {
        byte[] existing = { 10, 20, 30, 40, 50 };
        using var stream = new MemoryStream();
        stream.Write(existing, 0, existing.Length);
        stream.Position = 3;
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0;
        PdfDocument document = PdfDocument.Create()
            .TableDeferred(() => new[] {
                new[] { "First" },
                new[] { "Second" },
                new[] { "Third", "Unexpected column" }
            }, batchSize: 2, style: style);

        PdfSaveResult result = document.TrySaveWithEvidence(stream);

        Assert.False(result.Succeeded);
        Assert.Equal(existing, stream.ToArray());
        Assert.Equal(3, stream.Position);
    }

    [Fact]
    public void Save_DirectStreamOutputSupportsGeneratedEncryption() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions().Encryption("open", "owner"))
            .Paragraph(paragraph => paragraph.AddText("Direct encrypted stream"));
        using var stream = new MemoryStream();

        document.Save(stream);

        byte[] bytes = stream.ToArray();
        Assert.True(PdfInspector.Probe(bytes).HasEncryption);
        Assert.Contains(
            "Direct encrypted stream",
            PdfTextExtractor.ExtractAllText(bytes, (PdfTextLayoutOptions?)null, new PdfLoadOptions { Password = "open" }),
            StringComparison.Ordinal);
    }

    [Fact]
    public void Save_WritesGeneratedPdfToNonSeekableStreamWithValidOffsets() {
        using var stream = new NonSeekableWriteStream();

        PdfSaveResult result = BuildDocument("Non-seekable stream").TrySaveWithEvidence(stream);
        byte[] bytes = stream.ToArray();

        Assert.True(result.Succeeded, string.Join(" ", result.Diagnostics));
        Assert.Equal(bytes.LongLength, result.BytesWritten);
        Assert.Equal("Non-seekable stream", PdfInspector.Inspect(bytes).Properties.Title);
    }

    [Fact]
    public async Task SaveAsync_WritesPdfToWritableStream() {
        using var stream = new MemoryStream();

        await BuildDocument("Async stream save")
            .SaveAsync(stream);

        Assert.True(stream.Length > 0);

        stream.Position = 0;
        PdfDocumentInfo info = PdfInspector.Inspect(stream);

        Assert.Equal(1, info.PageCount);
        Assert.Equal("Async stream save", info.Properties.Title);
    }

    [Fact]
    public async Task SaveAsync_WithCanceledToken_DoesNotWriteToStream() {
        using var stream = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            BuildDocument("Canceled stream save").SaveAsync(stream, cancellationToken: cancellation.Token));

        Assert.Equal(0, stream.Length);
    }

    [Fact]
    public async Task TrySaveAsync_WithCanceledToken_PropagatesCancellation() {
        using var stream = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            BuildDocument("Canceled try-save").TrySaveWithEvidenceAsync(stream, cancellation.Token));

        Assert.Equal(0, stream.Length);
    }

    [Fact]
    public async Task Save_WritesPdfToPathOutputs() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-save-path-" + Guid.NewGuid().ToString("N"));
        string syncPath = Path.Combine(directory, "sync", "document.pdf");
        string asyncPath = Path.Combine(directory, "async", "document.pdf");

        try {
            BuildDocument("Path save").Save(syncPath);
            await BuildDocument("Async path save").SaveAsync(asyncPath);

            Assert.True(File.Exists(syncPath));
            Assert.True(File.Exists(asyncPath));

            Assert.Equal("Path save", PdfInspector.Inspect(syncPath).Properties.Title);
            Assert.Equal("Async path save", PdfInspector.Inspect(asyncPath).Properties.Title);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public async Task SaveAsync_FailIfExists_PreservesDestinationAtCommitBoundary() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-save-conflict-" + Guid.NewGuid().ToString("N"));
        string outputPath = Path.Combine(directory, "document.pdf");

        try {
            Directory.CreateDirectory(directory);
            byte[] existing = Encoding.UTF8.GetBytes("caller-owned destination");
            File.WriteAllBytes(outputPath, existing);

            await Assert.ThrowsAsync<IOException>(() => BuildDocument("Must not replace")
                .SaveAsync(outputPath, new PdfSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail }, cancellationToken:CancellationToken.None));

            Assert.Equal(existing, File.ReadAllBytes(outputPath));
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void Save_RejectsRenameBecauseItCannotReportTheWrittenName() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-save-rename-" + Guid.NewGuid().ToString("N"));
        string outputPath = Path.Combine(directory, "document.pdf");

        try {
            Directory.CreateDirectory(directory);
            byte[] existing = Encoding.UTF8.GetBytes("caller-owned destination");
            File.WriteAllBytes(outputPath, existing);

            ArgumentException error = Assert.Throws<ArgumentException>(() => BuildDocument("Must not be written")
                .Save(outputPath, new PdfSaveOptions { FileConflict = OfficeFileConflictPolicy.Rename }));

            Assert.Contains("Rename", error.Message, StringComparison.Ordinal);
            Assert.Equal(existing, File.ReadAllBytes(outputPath));
            Assert.Single(Directory.GetFiles(directory));
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public async Task SaveAsync_WithCanceledToken_DoesNotCreatePathOutput() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-save-canceled-" + Guid.NewGuid().ToString("N"));
        string outputPath = Path.Combine(directory, "out", "document.pdf");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            BuildDocument("Canceled path save").SaveAsync(outputPath, cancellationToken: cancellation.Token));

        Assert.False(Directory.Exists(directory));
        Assert.False(File.Exists(outputPath));
    }

    [Fact]
    public async Task SaveAsync_DefaultLiteralBindsToTheCancellationTokenOverload() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-save-default-token-" + Guid.NewGuid().ToString("N"));
        string outputPath = Path.Combine(directory, "document.pdf");
        try {
            await BuildDocument("Default cancellation token").SaveAsync(outputPath, default);

            Assert.True(File.Exists(outputPath));
            Assert.Equal("Default cancellation token", PdfInspector.Inspect(outputPath).Properties.Title);
        } finally {
            if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TrySaveAsync_WithCanceledToken_DoesNotCreatePathOutput() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-try-save-canceled-" + Guid.NewGuid().ToString("N"));
        string outputPath = Path.Combine(directory, "out", "document.pdf");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            BuildDocument("Canceled path try-save").TrySaveWithEvidenceAsync(outputPath, cancellation.Token));

        Assert.False(Directory.Exists(directory));
        Assert.False(File.Exists(outputPath));
    }

    [Fact]
    public async Task Save_RejectsNullAndReadOnlyStreams() {
        Assert.Throws<ArgumentNullException>(() => BuildDocument("Null").Save((Stream)null!));
        await Assert.ThrowsAsync<ArgumentNullException>(() => BuildDocument("Null").SaveAsync((Stream)null!));

        using var readOnly = new MemoryStream(new byte[8], writable: false);

        Assert.Throws<ArgumentException>(() => BuildDocument("Read only").Save(readOnly));
        await Assert.ThrowsAsync<ArgumentException>(() => BuildDocument("Read only").SaveAsync(readOnly));
    }

    [Fact]
    public async Task Save_RejectsInvalidPathOutputs() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-save-invalid-path-" + Guid.NewGuid().ToString("N"));

        try {
            Directory.CreateDirectory(directory);

            Assert.Throws<ArgumentNullException>(() => BuildDocument("Null").Save((string)null!));
            Assert.Throws<ArgumentException>(() => BuildDocument("Blank").Save(" "));
            var directoryException = Assert.Throws<ArgumentException>(() => BuildDocument("Directory").Save(directory));
            Assert.Equal("path", directoryException.ParamName);

            await Assert.ThrowsAsync<ArgumentNullException>(() => BuildDocument("Null").SaveAsync((string)null!));
            await Assert.ThrowsAsync<ArgumentException>(() => BuildDocument("Blank").SaveAsync(" "));
            var asyncDirectoryException = await Assert.ThrowsAsync<ArgumentException>(() => BuildDocument("Directory").SaveAsync(directory));
            Assert.Equal("path", asyncDirectoryException.ParamName);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static PdfDocument BuildDocument(string title) {
        return PdfDocument.Create()
            .WithInfo(title: title, author: "OfficeIMO")
            .Paragraph(p => p.AddText("PDF stream output."));
    }

    private sealed class NonSeekableWriteStream : Stream {
        private readonly MemoryStream _inner = new MemoryStream();

        public byte[] ToArray() => _inner.ToArray();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => _inner.Write(buffer, offset, count);
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
