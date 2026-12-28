using System.Collections.Concurrent;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using OfficeIMO.AI.IntelligenceX;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.AI.Tests;

public sealed class CompatibleAdapterTests {
    [Fact]
    public async Task DisposingDuringInferencePreservesActiveConnectionAndRejectsNewOperations() {
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var finish = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var server = new Server(async context => {
            started.TrySetResult();
            await finish.Task;
            await Reply(context, Answer);
        });
        using var executor = await IntelligenceXOfficeAIExecutor.ConnectAsync(Profile(), new() {
            Transport = OfficeAIIntelligenceXTransport.CompatibleHttp, Endpoint = server.Endpoint
        });
        Task<OfficeAIResult> pending = new OfficeAIEngine(executor).RunAsync(Document(), new() { Instruction = "Total?" });
        try {
            await started.Task.WaitAsync(TimeSpan.FromSeconds(15));
            executor.Dispose();
            executor.Dispose();
            await Assert.ThrowsAsync<ObjectDisposedException>(() => executor.ListModelsAsync());
        } finally { finish.TrySetResult(); }
        Assert.Equal(OfficeAIResultStatus.Completed, (await pending.WaitAsync(TimeSpan.FromSeconds(15))).Status);
        Assert.Single(server.Requests);
        await Assert.ThrowsAsync<ObjectDisposedException>(() => executor.GetAccountAsync());
    }

    [Theory]
    [InlineData(401, "provider-authentication-required")]
    [InlineData(403, "provider-access-denied")]
    [InlineData(404, "provider-not-found")]
    [InlineData(429, "provider-rate-limited")]
    [InlineData(503, "provider-unavailable")]
    public async Task HttpFailureKeepsSafeRecoveryCategoryAndAllowsAnExplicitRetry(int status, string code) {
        bool recovered = false;
        using var server = new Server(async context => {
            if (recovered) { await Reply(context, Answer); return; }
            context.Response.StatusCode = status;
            byte[] bytes = Encoding.UTF8.GetBytes("private provider payload: secret-token");
            context.Response.ContentLength64 = bytes.Length;
            await context.Response.OutputStream.WriteAsync(bytes); context.Response.Close();
        });
        using var executor = await IntelligenceXOfficeAIExecutor.ConnectAsync(Profile(), new() {
            Transport = OfficeAIIntelligenceXTransport.CompatibleHttp, Endpoint = server.Endpoint
        });
        var engine = new OfficeAIEngine(executor);
        var failed = await engine.RunAsync(Document(), new() { Instruction = "Total?" });
        Assert.Contains(code, failed.Diagnostics);
        Assert.DoesNotContain("secret-token", OfficeAIArtifacts.SerializeReport(Document(), failed));
        Assert.Single(server.Requests);
        recovered = true;
        var retry = await engine.RunAsync(Document(), new() { Instruction = "Total?" });
        Assert.Equal(OfficeAIResultStatus.Completed, retry.Status);
        Assert.Equal(2, server.Requests.Count);
    }

    private const string Answer = """
        {"claims":[{"text":"The total is 42.","evidence":[{"id":"e1","quote":"42"}]}],"fields":[],"blocks":[],"tables":[]}
        """;

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public async Task SameDocumentOperationWorksThroughLocalAndHostedCompatibleProfiles(bool local, bool schema) {
        using var server = new Server(context => Reply(context, Answer));
        using var executor = await IntelligenceXOfficeAIExecutor.ConnectAsync(Profile(local, schema), new() {
            Transport = OfficeAIIntelligenceXTransport.CompatibleHttp, Endpoint = server.Endpoint
        });
        OfficeAIResult result = await new OfficeAIEngine(executor).RunAsync(Document(), new() { Instruction = "What is the total?", AllowRemoteProcessing = !local });
        Assert.Equal(OfficeAIResultStatus.Completed, result.Status);
        Assert.Equal("The total is 42.", Assert.Single(result.Claims).Text);
        using var request = JsonDocument.Parse(Assert.Single(server.Requests).Body);
        Assert.Equal(schema, request.RootElement.TryGetProperty("response_format", out _));
        Assert.False(request.RootElement.TryGetProperty("tools", out _));
        Assert.Equal(!schema, result.Diagnostics.Contains("prompted-json-local-validation"));
    }

    [Fact]
    public async Task LocalEndpointDoesNotFollowRedirects() {
        using var server = new Server(context => {
            if (context.Request.Url!.AbsolutePath == "/v1/chat/completions") {
                context.Response.StatusCode = 307;
                context.Response.RedirectLocation = "/redirected";
                context.Response.Close(); return Task.CompletedTask;
            }
            return Reply(context, Answer);
        });
        using var executor = await IntelligenceXOfficeAIExecutor.ConnectAsync(Profile(), new() {
            Transport = OfficeAIIntelligenceXTransport.CompatibleHttp, Endpoint = server.Endpoint
        });
        OfficeAIResult result = await new OfficeAIEngine(executor).RunAsync(Document(), new() { Instruction = "Total?" });
        Assert.Equal(OfficeAIResultStatus.InvalidResponse, result.Status);
        Assert.Equal("/v1/chat/completions", Assert.Single(server.Requests).Path);
    }

    [Fact]
    public async Task FreshTreatmentRequestsDoNotReplayPriorDocumentText() {
        using var server = new Server(context => Reply(context, Answer));
        using var executor = await IntelligenceXOfficeAIExecutor.ConnectAsync(Profile(), new() {
            Transport = OfficeAIIntelligenceXTransport.CompatibleHttp, Endpoint = server.Endpoint
        });
        var engine = new OfficeAIEngine(executor);
        await engine.RunAsync(Document("prior-document-secret 42"), new() { Instruction = "Total?" });
        await engine.RunAsync(Document("current-document 42"), new() { Instruction = "Total?" });
        var calls = server.Requests.ToArray();
        Assert.Equal(2, calls.Length);
        Assert.DoesNotContain("prior-document-secret", calls[1].Body);
        Assert.Contains("current-document", calls[1].Body);
    }

    [Theory]
    [InlineData("https://example.invalid/v1")]
    [InlineData("http://user:secret@localhost:1234/v1")]
    [InlineData("http://localhost:1234/v1?key=secret")]
    public async Task InvalidLocalRoutesAreRejectedBeforeConnection(string endpoint) {
        await Assert.ThrowsAsync<ArgumentException>(() => IntelligenceXOfficeAIExecutor.ConnectAsync(Profile(), new() {
            Transport = OfficeAIIntelligenceXTransport.CompatibleHttp, Endpoint = new(endpoint)
        }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DeeplyNestedProviderContentAndEnvelopeFailWithoutTerminatingTheHost(bool envelope) {
        string deep = new string('[', 15_000) + "0" + new string(']', 15_000);
        using var server = new Server(async context => {
            if (!envelope) { await Reply(context, deep); return; }
            byte[] bytes = Encoding.UTF8.GetBytes("{\"unexpected\":" + deep + "}");
            context.Response.ContentType = "application/json"; context.Response.ContentLength64 = bytes.Length;
            await context.Response.OutputStream.WriteAsync(bytes); context.Response.Close();
        });
        using var executor = await IntelligenceXOfficeAIExecutor.ConnectAsync(Profile(), new() {
            Transport = OfficeAIIntelligenceXTransport.CompatibleHttp, Endpoint = server.Endpoint
        });
        var result = await new OfficeAIEngine(executor).RunAsync(Document(), new() { Instruction = "Total?" });
        Assert.Equal(OfficeAIResultStatus.InvalidResponse, result.Status);
        Assert.Empty(result.Claims);
        Assert.Single(server.Requests);
    }

    private static OfficeAIExecutionProfile Profile(bool local = true, bool schema = true) => new() {
        Id = "protocol-fixture", Provider = "fixture", Model = "fixture-model", IsLocal = local, EnforcesJsonSchema = schema
    };
    private static OfficeAIDocument Document(string text = "Total 42") => OfficeAIDocument.FromReadResult(Encoding.UTF8.GetBytes(text),
        new OfficeDocumentReadResult { Blocks = new[] { new OfficeDocumentBlock { Text = text } } });
    private static async Task Reply(HttpListenerContext context, string text) {
        byte[] bytes = JsonSerializer.SerializeToUtf8Bytes(new {
            choices = new[] { new { index = 0, message = new { role = "assistant", content = text }, finish_reason = "stop" } },
            usage = new { prompt_tokens = 10, completion_tokens = 10, total_tokens = 20 }
        });
        context.Response.ContentType = "application/json"; context.Response.ContentLength64 = bytes.Length;
        await context.Response.OutputStream.WriteAsync(bytes); context.Response.Close();
    }

    private sealed class Server : IDisposable {
        private readonly HttpListener _listener = new();
        private readonly Task _pending;
        private readonly TaskCompletionSource<bool> _stopping = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public Uri Endpoint { get; }
        public ConcurrentQueue<(string Path, string Body)> Requests { get; } = new();
        public Server(Func<HttpListenerContext, Task> respond) {
            using var reservation = new TcpListener(IPAddress.Loopback, 0); reservation.Start();
            int port = ((IPEndPoint)reservation.LocalEndpoint).Port; reservation.Stop();
            Endpoint = new Uri($"http://127.0.0.1:{port}/v1/");
            _listener.Prefixes.Add($"http://127.0.0.1:{port}/"); _listener.Start();
            _pending = Task.Run(() => RunAsync(respond));
        }
        private async Task RunAsync(Func<HttpListenerContext, Task> respond) {
            // A listener that closes while a wait for a request begins can leave that wait open for good.
            // The loop therefore ends on its own signal, and the listener closes after it.
            while (true) {
                Task<HttpListenerContext> next = _listener.GetContextAsync();
                if (await Task.WhenAny(next, _stopping.Task) != next) {
                    _ = next.ContinueWith(abandoned => abandoned.Exception, TaskContinuationOptions.OnlyOnFaulted);
                    return;
                }
                HttpListenerContext context = await next;
                using var reader = new StreamReader(context.Request.InputStream);
                Requests.Enqueue((context.Request.Url!.AbsolutePath, await reader.ReadToEndAsync()));
                try { await respond(context); }
                catch (Exception exception) when (exception is HttpListenerException && _stopping.Task.IsCompleted || exception is ObjectDisposedException) { return; }
            }
        }
        public void Dispose() {
            _stopping.TrySetResult(true);
            try { _pending.GetAwaiter().GetResult(); } finally { _listener.Close(); }
        }
    }
}
