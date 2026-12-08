using System.Text;
using OfficeIMO.Csv;
using Xunit;

namespace OfficeIMO.Csv.Tests;

public class CsvAsyncSaveContractTests
{
    [Theory]
    [InlineData(CsvCompressionType.None)]
    [InlineData(CsvCompressionType.GZip)]
    [InlineData(CsvCompressionType.Deflate)]
    [InlineData(CsvCompressionType.Brotli)]
#if NET6_0_OR_GREATER
    [InlineData(CsvCompressionType.ZLib)]
#endif
    public async Task SaveAsync_Replaces_Seekable_Stream_And_Rewinds(CsvCompressionType compression)
    {
        var document = CsvDocument.Parse("Name,Notes\nAlpha,\"Łódź, line1\nline2\"\n");
        var options = new CsvSaveOptions { NewLine = "\n", CompressionType = compression };
        using var expected = new MemoryStream();
        await document.SaveAsync(expected, options);

        using var output = new MemoryStream();
        byte[] previous = Encoding.UTF8.GetBytes(new string('x', 2048));
        output.Write(previous, 0, previous.Length);
        output.Position = 5;
        await document.SaveAsync(output, options);

        Assert.True(output.CanWrite);
        Assert.Equal(0, output.Position);
        Assert.Equal(expected.ToArray(), output.ToArray());
        Assert.Equal(document.ToString(), CsvDocument.Load(output,
            new CsvReaderOptions { CompressionType = compression }).ToString());
    }

    [Fact]
    public async Task SaveAsync_PreCanceled_Stream_Preserves_Contents_And_Position()
    {
        byte[] previous = Encoding.UTF8.GetBytes("existing content");
        using var output = new MemoryStream();
        output.Write(previous, 0, previous.Length);
        output.Position = 5;

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            CsvDocument.Parse("Name\nAlpha\n").SaveAsync(output,
                cancellationToken: new CancellationToken(canceled: true)));

        Assert.Equal(5, output.Position);
        Assert.Equal(previous, output.ToArray());
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData(CsvCompressionType.None)]
    [InlineData(CsvCompressionType.GZip)]
    [InlineData(CsvCompressionType.Deflate)]
    [InlineData(CsvCompressionType.Brotli)]
    public async Task SaveAsync_Uses_Async_Output_And_Leaves_Caller_Stream_Open(CsvCompressionType compression)
    {
        var document = CsvDocument.Parse("Name,Notes\nAlpha,\"line1\nline2\"\nBeta,\"a,b\"\n");
        using var output = new AsyncOnlyOutput();
        await document.SaveAsync(output, new CsvSaveOptions { CompressionType = compression });
        Assert.True(output.CanWrite);
        Assert.True(output.AsyncWrites > 0);
        using var input = new MemoryStream(output.Bytes);
        Assert.Equal(document.ToString(), CsvDocument.Load(input, new CsvReaderOptions { CompressionType = compression }).ToString());
    }

    [Fact]
    public async Task SaveAsync_Cancels_Pending_Destination_IO()
    {
        using var cancellation = new CancellationTokenSource();
        using var output = new AsyncOnlyOutput(block: true);
        var document = CsvDocument.Parse("Name\nAlpha\n");
        Task saving = document.SaveAsync(output, cancellationToken: cancellation.Token);
        Assert.Same(output.WriteStarted.Task, await Task.WhenAny(output.WriteStarted.Task, Task.Delay(5000)));
        cancellation.Cancel();
        Assert.Same(saving, await Task.WhenAny(saving, Task.Delay(5000)));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => saving);
    }

    [Fact]
    public async Task SaveAsync_Observes_Cancellation_During_Output()
    {
            using var cancellation = new CancellationTokenSource();
            var document = CsvDocument.Parse("Name\n" + new string('x', 300000) + "\n");
            using var output = new AsyncOnlyOutput(cancellation);
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => document.SaveAsync(output, cancellationToken: cancellation.Token));
            Assert.True(output.CanWrite);
            Assert.True(output.Length > 0);
    }

    [Fact]
    public async Task BrotliDecoderReadsShortAsyncOnlySourceThroughCsvBounds()
    {
        const string text = "Name,Value\nŁódź,7\n";
        byte[] bytes = CsvDocument.Parse(text).ToBytes(new CsvSaveOptions
        {
            CompressionType = CsvCompressionType.Brotli, NewLine = "\n"
        });
        using var input = new AsyncOnlyInput(bytes);
        using (var decoded = CsvFile.OpenReadStream(input, new CsvParsingSettings
        {
            CompressionType = CsvCompressionType.Brotli
        }, leaveOpen: true))
        using (var reader = new StreamReader(decoded))
        {
            Assert.Equal(text, await reader.ReadToEndAsync());
        }
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task BrotliDecoderCancelsPendingSourceRefill()
    {
        using var cancellation = new CancellationTokenSource();
        using var input = new AsyncOnlyInput(Array.Empty<byte>(), block: true);
        using var decoded = CsvFile.OpenReadStream(input, new CsvParsingSettings
        {
            CompressionType = CsvCompressionType.Brotli, CancellationToken = cancellation.Token
        }, leaveOpen: true);
#if NET8_0_OR_GREATER
        CancellationToken readToken = cancellation.Token;
#else
        // Legacy StreamReader does not pass a token to the decoder.
        CancellationToken readToken = default;
#endif
        Task<int> pending = decoded.ReadAsync(new byte[64], 0, 64, readToken);
        Assert.Same(input.Blocked.Task, await Task.WhenAny(input.Blocked.Task, Task.Delay(5000)));
        cancellation.Cancel();
        Assert.Same(pending, await Task.WhenAny(pending, Task.Delay(5000)));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => pending);
        Assert.True(input.CanRead);
    }

    private sealed class AsyncOnlyInput : Stream
    {
        private readonly MemoryStream _source;
        private readonly TaskCompletionSource<int>? _waiting;
        internal TaskCompletionSource<bool> Blocked { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal AsyncOnlyInput(byte[] bytes, bool block = false)
        {
            _source = new MemoryStream(bytes, writable: false);
            if (block) _waiting = new(TaskCreationOptions.RunContinuationsAsynchronously);
        }
        public override bool CanRead => _source.CanRead;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new InvalidOperationException("Synchronous input is forbidden.");
        public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken token)
        {
            await Task.Yield();
            if (_waiting is { } waiting)
            {
                using (token.Register(() => waiting.TrySetCanceled()))
                {
                    Blocked.TrySetResult(true);
                    return await waiting.Task.ConfigureAwait(false);
                }
            }
            return await _source.ReadAsync(buffer, offset, Math.Min(3, count), token).ConfigureAwait(false);
        }
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _waiting?.TrySetCanceled();
                _source.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    private sealed class AsyncOnlyOutput : Stream
    {
        private readonly MemoryStream _inner = new();
        private readonly CancellationTokenSource? _cancel;
        private readonly bool _block;
        internal TaskCompletionSource<bool> WriteStarted { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal AsyncOnlyOutput(CancellationTokenSource? cancel = null, bool block = false) { _cancel = cancel; _block = block; }
        internal int AsyncWrites { get; private set; }
        internal byte[] Bytes => _inner.ToArray();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => _inner.Length;
        public override long Position { get => _inner.Position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override Task FlushAsync(CancellationToken cancellationToken) { cancellationToken.ThrowIfCancellationRequested(); return Task.CompletedTask; }
        public override void Write(byte[] buffer, int offset, int count) => throw new InvalidOperationException("Synchronous I/O was used.");
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_block) return WaitForCancellationAsync(cancellationToken);
            AsyncWrites++;
            _inner.Write(buffer, offset, count);
            _cancel?.Cancel();
            return Task.CompletedTask;
        }
#if NET8_0_OR_GREATER
        public override void Write(ReadOnlySpan<byte> buffer) => throw new InvalidOperationException("Synchronous I/O was used.");
        public override async ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_block) { await WaitForCancellationAsync(cancellationToken); return; }
            AsyncWrites++;
            _inner.Write(buffer.Span);
            _cancel?.Cancel();
        }
#endif
        private async Task WaitForCancellationAsync(CancellationToken token)
        {
            var pending = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            WriteStarted.TrySetResult(true);
            using (token.Register(() => pending.TrySetCanceled())) await pending.Task;
        }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) { if (disposing) _inner.Dispose(); base.Dispose(disposing); }
    }
}
