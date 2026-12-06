using System.Net;
using OfficeIMO.Invoicing.KSeF;

namespace OfficeIMO.Invoicing.KSeF.Tests;

public class KsefTransportTests {
    [Theory]
    [InlineData("redirect")]
    [InlineData("too-large")]
    [InlineData("malformed")]
    [InlineData("quota")]
    public async Task ReadOnlyTransportBoundsAndRejectionsDoNotTriggerRetries(string scenario) {
        int calls = 0;
        using var handler = new ResponseHandler(request => {
            calls++;
            var response = new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(scenario == "malformed" ? "{" : "[]") };
            if (scenario == "redirect") { response.StatusCode = HttpStatusCode.TemporaryRedirect; response.Headers.Location = new Uri("https://untrusted.invalid/"); }
            if (scenario == "too-large") response.Content.Headers.ContentLength = 1024 * 1024 + 1;
            if (scenario == "quota") { response.StatusCode = (HttpStatusCode)429; response.Headers.RetryAfter = new System.Net.Http.Headers.RetryConditionHeaderValue(TimeSpan.FromSeconds(15)); }
            return response;
        });
        using var client = new KsefClient(handler: handler, utcNow: new KsefClock().UtcNow);
        if (scenario is "redirect" or "quota") {
            KsefApiException error = await Assert.ThrowsAsync<KsefApiException>(() => client.CheckEncryptionKeyAsync());
            if (scenario == "quota") Assert.Equal(TimeSpan.FromSeconds(15), error.RetryAfter);
        } else await Assert.ThrowsAsync<InvalidDataException>(() => client.CheckEncryptionKeyAsync());
        Assert.Equal(1, calls);
    }
    [Fact]
    public async Task AResponseWhoseDisposeThrowsAtTheDeadlineEndsTheRequestAsCancelled() {
        using var handler = new ResponseHandler(_ => new HttpResponseMessage(HttpStatusCode.OK) { Content = new StalledContent() });
        using var client = new KsefClient(handler: handler, utcNow: new KsefClock().UtcNow, requestTimeout: TimeSpan.FromSeconds(1));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => client.CheckEncryptionKeyAsync());
    }

    /// <summary>A body whose read ignores the token, as on .NET Framework, and whose disposal throws.</summary>
    private sealed class StalledContent : HttpContent {
        private readonly StalledStream _stream = new();
        protected override Task<Stream> CreateContentReadStreamAsync() => Task.FromResult<Stream>(_stream);
        protected override Task SerializeToStreamAsync(Stream stream, System.Net.TransportContext? context) => throw new NotSupportedException();
        protected override bool TryComputeLength(out long length) { length = 0; return false; }
        protected override void Dispose(bool disposing) {
            _stream.Dispose();
            throw new IOException("The connection failed while closing.");
        }
    }

    private sealed class StalledStream : Stream {
        private readonly TaskCompletionSource<int> _read = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) => _read.Task;
        public override int Read(byte[] buffer, int offset, int count) => _read.Task.GetAwaiter().GetResult();
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            _read.TrySetException(new ObjectDisposedException(nameof(StalledStream)));
            base.Dispose(disposing);
        }
    }

    private sealed class ResponseHandler(Func<HttpRequestMessage, HttpResponseMessage> response) : HttpMessageHandler {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) => Task.FromResult(response(request));
    }
}
