using OfficeIMO.IWork;

namespace OfficeIMO.IWork.Tests;

// The stream copy is shared by every format that saves finished bytes; Keynote stands in for them.
public sealed class IWorkSaveCancellationTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CancelingASaveToAStreamThatCannotSeekStopsAfterTheCurrentWrite(bool asynchronous) {
        using IWorkKeynoteDocument document = CreateLargeDocument();
        long complete = document.ToBytes().LongLength;
        using var cancellation = new CancellationTokenSource();
        using var stream = new CancelOnFirstWriteStream(cancellation, canSeek: false);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => SaveAsync(document, stream, asynchronous, cancellation.Token));

        Assert.Equal(1, stream.Writes);
        Assert.InRange(stream.Length, 1, complete - 1);
        Assert.True(stream.CanWrite);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CancelingWhileASeekableStreamIsReplacedStillWritesACompleteDocument(bool asynchronous) {
        using IWorkKeynoteDocument document = CreateLargeDocument();
        using var cancellation = new CancellationTokenSource();
        using var stream = new CancelOnFirstWriteStream(cancellation, canSeek: true);

        await SaveAsync(document, stream, asynchronous, cancellation.Token);

        Assert.True(cancellation.IsCancellationRequested);
        Assert.Equal(document.ToBytes(), stream.ToArray());
    }

    private static IWorkKeynoteDocument CreateLargeDocument() {
        IWorkKeynoteDocument document = IWorkKeynoteDocument.Create();
        document.AddSlide().AddText(new string('a', 150_000), OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(960), OfficeLength.Points(540));
        return document;
    }

    private static Task SaveAsync(IWorkKeynoteDocument document, Stream stream, bool asynchronous, CancellationToken token) =>
        asynchronous ? document.SaveAsync(stream, cancellationToken: token) : Task.Run(() => document.Save(stream, cancellationToken: token));

    private sealed class CancelOnFirstWriteStream(CancellationTokenSource cancellation, bool canSeek) : MemoryStream {
        public int Writes { get; private set; }
        public override bool CanSeek => canSeek;

        public override void Write(byte[] buffer, int offset, int count) {
            base.Write(buffer, offset, count);
            Writes++;
            cancellation.Cancel();
        }

        // Ignores the token, as some destinations do, so the writer has to stop on its own.
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            Write(buffer, offset, count);
            return Task.CompletedTask;
        }

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default) {
            byte[] bytes = buffer.ToArray();
            Write(bytes, 0, bytes.Length);
            return default;
        }
    }
}
