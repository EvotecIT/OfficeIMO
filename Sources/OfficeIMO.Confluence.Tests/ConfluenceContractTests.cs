using OfficeIMO.Markdown;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Confluence;
using Xunit;

namespace OfficeIMO.Confluence.Tests;

public sealed class ConfluenceContractTests {
    [Fact]
    public void Session_RejectsCredentialsEmbeddedInSiteUri() {
        var options = new ConfluenceSessionOptions { SiteUri = new Uri("https://user:secret@example.atlassian.net/") };

        Assert.Throws<ArgumentException>(() => new ConfluenceSession(new ConfluenceBearerCredentialSource("token"), options));
    }

    [Fact]
    public async Task DirectSession_NormalizesSitePathBeforeResolvingApiRequests() {
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "page-adf.json"));
        var handler = new RecordingHandler(_ => Response(HttpStatusCode.OK, fixture));
        using ConfluenceClient client = CreateClient(handler, configure: options => options.SiteUri = new Uri("https://example.atlassian.net/wiki/"));

        await client.GetPageAsync("123");

        Uri requestUri = handler.Requests.Single().RequestUri!;
        Assert.Equal("https://example.atlassian.net/wiki/api/v2/pages/123?body-format=atlas_doc_format", requestUri.AbsoluteUri);
    }

    [Fact]
    public async Task PageBatch_ExposesDecodedNextCursor() {
        var handler = new RecordingHandler(_ => Response(HttpStatusCode.OK, "{\"results\":[],\"_links\":{\"next\":\"/wiki/api/v2/pages?limit=25&cursor=abc%2B123\"}}"));
        using ConfluenceClient client = CreateClient(handler);

        ConfluencePageBatch batch = await client.GetPagesAsync();

        Assert.Equal("abc+123", batch.NextCursor);
    }

    [Fact]
    public async Task PageBatch_UsesLinkHeaderWhenBodyDoesNotContainNextLink() {
        var handler = new RecordingHandler(_ => {
            HttpResponseMessage response = Response(HttpStatusCode.OK, "{\"results\":[]}");
            response.Headers.TryAddWithoutValidation("Link", "<https://example.atlassian.net/wiki/api/v2/pages?limit=25&cursor=header%2Bcursor>; rel=\"next\"");
            return response;
        });
        using ConfluenceClient client = CreateClient(handler);

        ConfluencePageBatch batch = await client.GetPagesAsync();

        Assert.Equal("header+cursor", batch.NextCursor);
    }

    [Fact]
    public async Task GetPage_UsesV2BodyFormatAndCallerCredentialSource() {
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "page-adf.json"));
        var handler = new RecordingHandler(_ => Response(HttpStatusCode.OK, fixture));
        using ConfluenceClient client = CreateClient(handler, new ConfluenceBasicCredentialSource("person@example.com", "token"));

        ConfluencePage page = await client.GetPageAsync("123", ConfluenceBodyFormat.AtlasDocFormat);

        Assert.Equal("Status", page.Title);
        Assert.Equal("/wiki/api/v2/pages/123?body-format=atlas_doc_format", handler.Requests.Single().RequestUri!.PathAndQuery);
        Assert.Equal("Basic", handler.Requests.Single().Headers.Authorization!.Scheme);
    }

    [Fact]
    public async Task OAuthSession_UsesCloudGatewayAndDefensiveOptionsSnapshot() {
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "page-adf.json"));
        var handler = new RecordingHandler(_ => Response(HttpStatusCode.OK, fixture));
        var options = new ConfluenceSessionOptions {
            SiteUri = new Uri("https://example.atlassian.net/"),
            CloudId = "cloud-123",
            HttpClient = new HttpClient(handler),
        };
        var session = new ConfluenceSession(new ConfluenceBearerCredentialSource("token"), options);
        options.SiteUri = new Uri("https://attacker.invalid/");
        ConfluenceSessionOptions exposed = session.Options;
        exposed.CloudId = "changed";
        using ConfluenceClient client = session.CreateClient();

        await client.GetPageAsync("123");

        Uri requestUri = handler.Requests.Single().RequestUri!;
        Assert.Equal("api.atlassian.com", requestUri.Host);
        Assert.Equal("/ex/confluence/cloud-123/wiki/api/v2/pages/123?body-format=atlas_doc_format", requestUri.PathAndQuery);
        Assert.Equal("Bearer", handler.Requests.Single().Headers.Authorization!.Scheme);
    }

    [Theory]
    [InlineData(ConfluenceBodyFormat.Storage)]
    [InlineData(ConfluenceBodyFormat.AtlasDocFormat)]
    public void ContentConversions_HonorMaxOutputBytes(ConfluenceBodyFormat format) {
        MarkdownDocument markdown = MarkdownDocument.Parse("# Ready\n\nA paragraph long enough to pass a tiny budget.");
        Assert.Throws<OfficeLimitExceededException>(() => markdown.ToConfluence(new MarkdownConfluenceExportOptions { Format = format, MaxOutputBytes = 16 }));
        ConfluencePageBody body = markdown.ToConfluence(new MarkdownConfluenceExportOptions { Format = format });

        var page = new ConfluencePage { Body = new ConfluencePageBodies() };
        if (format == ConfluenceBodyFormat.Storage) page.Body.Storage = body; else page.Body.AtlasDocFormat = body;
        Assert.Throws<OfficeLimitExceededException>(() => page.ToHtml(new ConfluenceHtmlExportOptions { MaxOutputBytes = 16 }));
        Assert.Contains("Ready", page.ToHtml());
    }

    [Fact]
    public void PageDatesFollowTheCultureOfTheExport() {
        var page = new ConfluencePage { Body = new ConfluencePageBodies { AtlasDocFormat = new ConfluencePageBody {
            Representation = "atlas_doc_format",
            Value = """{"version":1,"type":"doc","content":[{"type":"paragraph","content":[{"type":"date","attrs":{"timestamp":"1798070400000"}}]}]}"""
        } } };
        var german = System.Globalization.CultureInfo.GetCultureInfo("de-DE");

        Assert.Contains("2026-12-24", page.ToHtml());
        Assert.Contains("24.12.2026", page.ToHtml(new ConfluenceHtmlExportOptions { Culture = german }));
        Assert.Contains("24.12.2026", page.ToMarkdown(new ConfluenceMarkdownExportOptions { Culture = german }).ToMarkdown());
    }

    [Fact]
    public void UpdatePlan_IsDryAndCarriesOptimisticVersion() {
        ConfluencePageBody body = MarkdownDocument.Parse("# Ready").ToConfluence();

        ConfluencePageWritePlan plan = ConfluenceClient.PlanUpdatePage(new ConfluencePageUpdateRequest {
            PageId = "123",
            Title = "Ready",
            VersionNumber = 8,
            VersionMessage = "generated",
            Body = body,
        });

        Assert.Equal("PUT", plan.Method);
        Assert.Equal("/wiki/api/v2/pages/123", plan.RelativeUri);
        Assert.Contains("\"number\":8", plan.Payload);
        Assert.Contains("atlas_doc_format", plan.Payload);
    }

    [Fact]
    public async Task NonIdempotentWrite_IsNotRetriedAfterServiceFailure() {
        var handler = new RecordingHandler(_ => Response(HttpStatusCode.ServiceUnavailable, "{\"message\":\"later\"}"));
        using ConfluenceClient client = CreateClient(handler);
        var request = new ConfluencePageCreateRequest {
            SpaceId = "42",
            Title = "Status",
            Body = MarkdownDocument.Parse("Ready").ToConfluence(),
        };

        await Assert.ThrowsAsync<ConfluenceApiException>(() => client.CreatePageAsync(request));
        Assert.Single(handler.Requests);
    }

    [Fact]
    public async Task SafeRead_RetriesRateLimit() {
        int attempt = 0;
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "page-adf.json"));
        var handler = new RecordingHandler(_ => ++attempt == 1 ? Response((HttpStatusCode)429, "{}") : Response(HttpStatusCode.OK, fixture));
        using ConfluenceClient client = CreateClient(handler, configure: options => { options.RetryBaseDelay = TimeSpan.Zero; options.RetryMaxDelay = TimeSpan.Zero; });

        ConfluencePage page = await client.GetPageAsync("123");

        Assert.Equal("123", page.Id);
        Assert.Equal(2, handler.Requests.Count);
    }

    [Fact]
    public async Task SafeRead_RetriesTransportFailure() {
        int attempt = 0;
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "page-adf.json"));
        var handler = new RecordingHandler(_ => ++attempt == 1 ? throw new HttpRequestException("transient") : Response(HttpStatusCode.OK, fixture));
        using ConfluenceClient client = CreateClient(handler, configure: options => { options.RetryBaseDelay = TimeSpan.Zero; options.RetryMaxDelay = TimeSpan.Zero; });

        ConfluencePage page = await client.GetPageAsync("123");

        Assert.Equal("123", page.Id);
        Assert.Equal(2, attempt);
    }

    [Fact]
    public async Task SafeRead_RetriesTransientResponseBodyFailure() {
        int attempt = 0;
        string fixture = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "page-adf.json"));
        var handler = new RecordingHandler(_ => ++attempt == 1
            ? new HttpResponseMessage(HttpStatusCode.OK) { Content = new ThrowingReadContent() }
            : Response(HttpStatusCode.OK, fixture));
        using ConfluenceClient client = CreateClient(handler, configure: options => { options.RetryBaseDelay = TimeSpan.Zero; options.RetryMaxDelay = TimeSpan.Zero; });

        ConfluencePage page = await client.GetPageAsync("123");

        Assert.Equal("123", page.Id);
        Assert.Equal(2, attempt);
    }

    [Fact]
    public async Task DeletePage_IsPlannableAndNotRetried() {
        var handler = new RecordingHandler(_ => Response(HttpStatusCode.ServiceUnavailable, "{\"message\":\"later\"}"));
        using ConfluenceClient client = CreateClient(handler);

        ConfluencePageWritePlan plan = ConfluenceClient.PlanDeletePage("123", purge: true, draft: true);
        await Assert.ThrowsAsync<ConfluenceApiException>(() => client.DeletePageAsync("123", purge: true, draft: true));

        Assert.Equal("DELETE", plan.Method);
        Assert.Equal("/wiki/api/v2/pages/123?purge=true&draft=true", plan.RelativeUri);
        Assert.Empty(plan.Payload);
        Assert.Single(handler.Requests);
    }

    [Fact]
    public void ManagedSection_ReplacesOnlyMarkedContentAndProducesHashes() {
        string original = "<p>Owner content</p>\n<!-- officeimo:section:report:start -->\nold\n<!-- officeimo:section:report:end -->\n<p>Tail</p>";

        ConfluenceManagedSectionResult result = ConfluenceManagedSection.Apply(original, "report", "<p>new</p>");

        Assert.Contains("<p>Owner content</p>", result.UpdatedBody);
        Assert.Contains("<p>new</p>", result.UpdatedBody);
        Assert.Contains("<p>Tail</p>", result.UpdatedBody);
        Assert.True(result.Changed);
        Assert.NotEqual(result.OriginalSha256, result.UpdatedSha256);
    }

    [Fact]
    public void ManagedSection_HashesUtf8AcrossSurrogateChunkBoundary() {
        string original = new string('a', 4095) + "🚀" +
            "<!-- officeimo:section:report:start -->\nold\n<!-- officeimo:section:report:end -->";

        ConfluenceManagedSectionResult result = ConfluenceManagedSection.Apply(original, "report", "new 🚀 content");

        Assert.Equal(ComputeSha256(original), result.OriginalSha256);
        Assert.Equal(ComputeSha256(result.UpdatedBody), result.UpdatedSha256);
    }

    [Fact]
    public async Task AttachmentUpload_UsesMultipartAndXsrfHeader() {
        var handler = new RecordingHandler(request => {
            Assert.Equal(HttpMethod.Post, request.Method);
            Assert.True(request.Headers.Contains("X-Atlassian-Token"));
            Assert.NotNull(request.Content);
            Assert.StartsWith("multipart/form-data", request.Content!.Headers.ContentType!.MediaType);
            return Response(HttpStatusCode.OK, "{\"results\":[{\"id\":\"a1\",\"title\":\"report.txt\",\"extensions\":{\"mediaType\":\"text/plain\",\"fileSize\":5},\"_links\":{\"download\":\"/download/attachments/123/report.txt\"}}]}" );
        });
        using ConfluenceClient client = CreateClient(handler);

        IReadOnlyList<ConfluenceAttachment> result = await client.UploadAttachmentAsync("123", new ConfluenceAttachmentUpload {
            FileName = "report.txt",
            ContentType = "text/plain",
            Content = Encoding.UTF8.GetBytes("ready"),
        });

        ConfluenceAttachment attachment = Assert.Single(result);
        Assert.Equal("a1", attachment.Id);
        Assert.Equal("123", attachment.PageId);
        Assert.Equal("text/plain", attachment.MediaType);
        Assert.Equal(5, attachment.FileSize);
        Assert.Equal("/download/attachments/123/report.txt", attachment.DownloadLink);
    }

    [Fact]
    public async Task AttachmentStreamingUpload_LeavesCallerStreamOpen() {
        string? uploaded = null;
        var handler = new RecordingHandler(request => {
            uploaded = request.Content!.ReadAsStringAsync().GetAwaiter().GetResult();
            return Response(HttpStatusCode.OK, "{\"results\":[]}");
        });
        using ConfluenceClient client = CreateClient(handler);
        using var content = new MemoryStream(Encoding.UTF8.GetBytes("stream-ready"));

        await client.UploadAttachmentAsync("123", new ConfluenceAttachmentStreamUpload {
            FileName = "report.txt",
            ContentType = "text/plain",
            Content = content,
        });

        Assert.True(content.CanRead);
        Assert.Contains("stream-ready", uploaded);
    }

    [Fact]
    public async Task AttachmentDownload_StreamsToCallerDestination() {
        var handler = new RecordingHandler(_ => new HttpResponseMessage(HttpStatusCode.OK) {
            Content = new ByteArrayContent(Encoding.UTF8.GetBytes("download-ready")),
        });
        using ConfluenceClient client = CreateClient(handler);
        using var destination = new MemoryStream();

        await client.DownloadAttachmentAsync("123", "a1", destination);

        Assert.Equal("download-ready", Encoding.UTF8.GetString(destination.ToArray()));
    }

    [Fact]
    public async Task AttachmentDownload_DoesNotStageResponseInSharedTemporaryStorage() {
        string tempRoot = Path.GetTempPath();
        var before = new HashSet<string>(Directory.EnumerateFiles(tempRoot, "officeimo-confluence-*.tmp"), StringComparer.Ordinal);
        string[] createdDuringRequest = Array.Empty<string>();
        var handler = new RecordingHandler(_ => {
            createdDuringRequest = Directory.EnumerateFiles(tempRoot, "officeimo-confluence-*.tmp")
                .Where(path => !before.Contains(path))
                .ToArray();
            return new HttpResponseMessage(HttpStatusCode.OK) {
                Content = new ByteArrayContent(Encoding.UTF8.GetBytes("direct-stream")),
            };
        });
        using ConfluenceClient client = CreateClient(handler);
        using var destination = new MemoryStream();

        await client.DownloadAttachmentAsync("123", "a1", destination);

        Assert.Empty(createdDuringRequest);
        Assert.Equal("direct-stream", Encoding.UTF8.GetString(destination.ToArray()));
    }

    [Fact]
    public async Task AttachmentDownload_RetryDoesNotAppendToPartialDestination() {
        int attempt = 0;
        var handler = new RecordingHandler(_ => ++attempt == 1
            ? new HttpResponseMessage(HttpStatusCode.OK) {
                Content = new StreamContent(new PartialReadFailureStream(Encoding.UTF8.GetBytes("partial"))),
            }
            : new HttpResponseMessage(HttpStatusCode.OK) {
                Content = new ByteArrayContent(Encoding.UTF8.GetBytes("complete")),
            });
        using ConfluenceClient client = CreateClient(handler, configure: options => {
            options.RetryBaseDelay = TimeSpan.Zero;
            options.RetryMaxDelay = TimeSpan.Zero;
        });
        using var destination = new MemoryStream();
        byte[] prefix = Encoding.UTF8.GetBytes("prefix:");
        destination.Write(prefix, 0, prefix.Length);

        await client.DownloadAttachmentAsync("123", "a1", destination);

        Assert.Equal(2, attempt);
        Assert.Equal("prefix:complete", Encoding.UTF8.GetString(destination.ToArray()));
    }

    [Fact]
    public async Task AttachmentDownload_NonSeekableDestinationRetriesBeforeWriting() {
        int attempt = 0;
        var handler = new RecordingHandler(_ => ++attempt == 1
            ? Response(HttpStatusCode.ServiceUnavailable, "later")
            : new HttpResponseMessage(HttpStatusCode.OK) {
                Content = new ByteArrayContent(Encoding.UTF8.GetBytes("complete")),
            });
        using ConfluenceClient client = CreateClient(handler, configure: options => {
            options.RetryBaseDelay = TimeSpan.Zero;
            options.RetryMaxDelay = TimeSpan.Zero;
        });
        using var storage = new MemoryStream();
        using var destination = new NonSeekableWriteStream(storage);

        await client.DownloadAttachmentAsync("123", "a1", destination);

        Assert.Equal(2, attempt);
        Assert.Equal("complete", Encoding.UTF8.GetString(storage.ToArray()));
    }

    [Fact]
    public async Task AttachmentDownload_NonSeekableDestinationDoesNotRetryAfterWritingStarts() {
        int attempt = 0;
        var handler = new RecordingHandler(_ => {
            attempt++;
            return new HttpResponseMessage(HttpStatusCode.OK) {
                Content = new StreamContent(new PartialReadFailureStream(Encoding.UTF8.GetBytes("partial"))),
            };
        });
        using ConfluenceClient client = CreateClient(handler, configure: options => {
            options.RetryBaseDelay = TimeSpan.Zero;
            options.RetryMaxDelay = TimeSpan.Zero;
        });
        using var storage = new MemoryStream();
        using var destination = new NonSeekableWriteStream(storage);

        await Assert.ThrowsAsync<HttpRequestException>(() =>
            client.DownloadAttachmentAsync("123", "a1", destination));

        Assert.Equal(1, attempt);
        Assert.Equal("partial", Encoding.UTF8.GetString(storage.ToArray()));
    }

    [Fact]
    public async Task AttachmentDownload_RejectsSeekableDestinationThatWouldOverwriteExistingData() {
        int requests = 0;
        var handler = new RecordingHandler(_ => {
            requests++;
            return new HttpResponseMessage(HttpStatusCode.OK) {
                Content = new ByteArrayContent(Encoding.UTF8.GetBytes("replacement")),
            };
        });
        using ConfluenceClient client = CreateClient(handler);
        using var destination = new MemoryStream(Encoding.UTF8.GetBytes("preserve-me"), writable: true);
        destination.Position = 0;

        await Assert.ThrowsAsync<ArgumentException>(() =>
            client.DownloadAttachmentAsync("123", "a1", destination));

        Assert.Equal(0, requests);
        Assert.Equal("preserve-me", Encoding.UTF8.GetString(destination.ToArray()));
    }

    private static ConfluenceClient CreateClient(RecordingHandler handler, IConfluenceCredentialSource? credential = null, Action<ConfluenceSessionOptions>? configure = null) {
        var options = new ConfluenceSessionOptions {
            SiteUri = new Uri("https://example.atlassian.net/"),
            HttpClient = new HttpClient(handler),
        };
        configure?.Invoke(options);
        return new ConfluenceSession(credential ?? new ConfluenceBearerCredentialSource("token"), options).CreateClient();
    }

    private static HttpResponseMessage Response(HttpStatusCode status, string body) => new HttpResponseMessage(status) {
        Content = new StringContent(body, Encoding.UTF8, "application/json"),
    };

    private static string ComputeSha256(string value) {
        using SHA256 sha = SHA256.Create();
        byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(value));
        return string.Concat(hash.Select(item => item.ToString("x2", System.Globalization.CultureInfo.InvariantCulture)));
    }

    private sealed class ThrowingReadContent : HttpContent {
        protected override Task SerializeToStreamAsync(Stream stream, TransportContext? context) =>
            Task.FromException(new HttpRequestException("transient response body failure"));

        protected override bool TryComputeLength(out long length) {
            length = 0;
            return false;
        }
    }

    private sealed class PartialReadFailureStream : Stream {
        private readonly byte[] _prefix;
        private int _position;

        internal PartialReadFailureStream(byte[] prefix) => _prefix = prefix;

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }

        public override int Read(byte[] buffer, int offset, int count) {
            if (_position >= _prefix.Length) throw new HttpRequestException("transient partial response body failure");
            int copied = Math.Min(count, _prefix.Length - _position);
            Array.Copy(_prefix, _position, buffer, offset, copied);
            _position += copied;
            return copied;
        }

        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            try {
                cancellationToken.ThrowIfCancellationRequested();
                return Task.FromResult(Read(buffer, offset, count));
            } catch (Exception exception) {
                return Task.FromException<int>(exception);
            }
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class NonSeekableWriteStream : Stream {
        private readonly Stream _inner;

        internal NonSeekableWriteStream(Stream inner) => _inner = inner;

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => _inner.Flush();
        public override Task FlushAsync(CancellationToken cancellationToken) => _inner.FlushAsync(cancellationToken);
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => _inner.Write(buffer, offset, count);
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            _inner.WriteAsync(buffer, offset, count, cancellationToken);
    }

    private sealed class RecordingHandler : HttpMessageHandler {
        private readonly Func<HttpRequestMessage, HttpResponseMessage> _respond;
        internal RecordingHandler(Func<HttpRequestMessage, HttpResponseMessage> respond) => _respond = respond;
        internal List<HttpRequestMessage> Requests { get; } = new List<HttpRequestMessage>();

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) {
            var snapshot = new HttpRequestMessage(request.Method, request.RequestUri);
            snapshot.Headers.Authorization = request.Headers.Authorization == null ? null : new AuthenticationHeaderValue(request.Headers.Authorization.Scheme, request.Headers.Authorization.Parameter);
            foreach (var header in request.Headers.Where(header => !string.Equals(header.Key, "Authorization", StringComparison.OrdinalIgnoreCase))) snapshot.Headers.TryAddWithoutValidation(header.Key, header.Value);
            snapshot.Content = request.Content;
            Requests.Add(snapshot);
            return Task.FromResult(_respond(request));
        }
    }
}
