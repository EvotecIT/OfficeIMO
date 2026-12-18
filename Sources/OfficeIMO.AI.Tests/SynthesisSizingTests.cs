using System.Text.Json;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.AI.Tests;

public sealed class SynthesisSizingTests {
    [Fact]
    public async Task TypedSynthesisFailurePreservesDraftsAndRecoveryCategory() {
        var executor = new SizedExecutor { SynthesisFailure = OfficeAIExecutionFailure.RateLimited };
        var document = OfficeAIDocument.FromReadResult([1], new OfficeDocumentReadResult {
            Blocks = [new() { Text = "Alpha" }, new() { Text = "Beta" }]
        });
        var result = await new OfficeAIEngine(executor).RunAsync(document, new() {
            Operation = OfficeAIOperation.Summarize, Instruction = "Summarize", Limits = new() { MaxRequestCharacters = 4096 }
        });
        Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
        Assert.Equal(OfficeAISynthesisStatus.Incomplete, result.SynthesisStatus);
        Assert.Equal(2, result.Claims.Count);
        Assert.Equal(3, result.RequestCount);
        Assert.Contains("provider-rate-limited", result.Diagnostics);
    }

    [Theory]
    [InlineData(false, "exception")]
    [InlineData(true, "exception")]
    [InlineData(false, "negative")]
    [InlineData(true, "negative")]
    public async Task MeasurementFailureRetainsDraftsAndSanitizesPlanningErrors(bool duringSynthesis, string failure) {
        var executor = new SizedExecutor { FailMeasurementAt = duringSynthesis ? "synthesis" : "planning", MeasurementFailure = failure };
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, new OfficeDocumentReadResult {
            Blocks = new[] { new OfficeDocumentBlock { Text = "Alpha" }, new OfficeDocumentBlock { Text = "Beta" } }
        });
        var task = new OfficeAIEngine(executor).RunAsync(document, new() { Operation = OfficeAIOperation.Summarize,
            Instruction = "Summarize", Limits = new() { MaxRequestCharacters = 4096 } });
        if (duringSynthesis) {
            var result = await task;
            Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
            Assert.Equal(OfficeAISynthesisStatus.Incomplete, result.SynthesisStatus);
            Assert.Equal(2, result.Claims.Count);
            Assert.Equal(2, result.RequestCount);
            Assert.Contains("synthesis-measurement-failed", result.Diagnostics);
            Assert.DoesNotContain("sensitive", JsonSerializer.Serialize(result), StringComparison.Ordinal);
        } else {
            var exception = await Assert.ThrowsAsync<InvalidDataException>(() => task);
            Assert.DoesNotContain("sensitive", exception.ToString(), StringComparison.Ordinal);
            Assert.Null(exception.InnerException);
            Assert.Empty(executor.Requests);
        }
    }

    [Theory]
    [InlineData(false, "fatal")]
    [InlineData(true, "fatal")]
    [InlineData(false, "canceled")]
    [InlineData(true, "canceled")]
    public async Task MeasurementPreservesResourceFailureAndCancellation(bool duringSynthesis, string failure) {
        using var cancellation = new CancellationTokenSource();
        var executor = new SizedExecutor { FailMeasurementAt = duringSynthesis ? "synthesis" : "planning",
            MeasurementFailure = failure, Cancellation = cancellation };
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, new OfficeDocumentReadResult {
            Blocks = new[] { new OfficeDocumentBlock { Text = "Alpha" }, new OfficeDocumentBlock { Text = "Beta" } }
        });
        var task = new OfficeAIEngine(executor).RunAsync(document, new() { Operation = OfficeAIOperation.Summarize,
            Instruction = "Summarize", Limits = new() { MaxRequestCharacters = 4096 } }, cancellationToken: cancellation.Token);
        if (failure == "fatal") await Assert.ThrowsAsync<OutOfMemoryException>(() => task);
        else await Assert.ThrowsAnyAsync<OperationCanceledException>(() => task);
    }

    [Fact]
    public async Task GroupsRespectTransportLimitsWhenRequestIdsGainADigit() {
        var executor = new SizedExecutor();
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, new OfficeDocumentReadResult {
            Blocks = Enumerable.Range(0, 20).Select(index => new OfficeDocumentBlock { Text = "Fact " + index }).ToArray()
        });
        await new OfficeAIEngine(executor).RunAsync(document, new() { Operation = OfficeAIOperation.Summarize,
            Instruction = "Summarize", Limits = new() { MaxRequestCharacters = 4096, MaxRequests = 100 } });
        Assert.Contains(executor.Requests, request => request.RequestId.EndsWith("-summary-10", StringComparison.Ordinal));
        Assert.All(executor.Requests, request => Assert.InRange(executor.MeasureRequestCharacters(request), 1, 4096));
    }

    [Theory]
    [InlineData(1, 6, OfficeAISynthesisStatus.Incomplete)]
    [InlineData(3, 4, OfficeAISynthesisStatus.Completed)]
    public async Task ConfiguredReserveFundsHierarchicalSynthesisWithinTheTotalBudget(int reserve, int processed, OfficeAISynthesisStatus status) {
        var executor = new SizedExecutor();
        var document = OfficeAIDocument.FromReadResult([1], new OfficeDocumentReadResult {
            Blocks = Enumerable.Range(0, 6).Select(index => new OfficeDocumentBlock { Text = "Fact " + index }).ToArray()
        });
        var result = await new OfficeAIEngine(executor).RunAsync(document, new() {
            Operation = OfficeAIOperation.Summarize, Instruction = "Summarize",
            Limits = new() { MaxRequests = 7, ReservedSynthesisRequests = reserve, MaxRequestCharacters = 4096 }
        });
        Assert.Equal(status, result.SynthesisStatus);
        Assert.Equal(processed, result.ProcessedEvidenceIds.Count);
        Assert.Equal(6 - processed, result.OmittedEvidenceIds.Count);
        Assert.InRange(result.RequestCount, 1, 7);
        Assert.Equal(executor.Requests.Count, result.RequestCount);
        if (status == OfficeAISynthesisStatus.Completed) {
            Assert.Equal(7, result.RequestCount);
            Assert.Equal(4, Assert.Single(result.Claims).Citations.Count);
        } else Assert.Contains("synthesis-request-budget-exceeded", result.Diagnostics);
    }

    [Theory]
    [InlineData(OfficeAIOperation.ExtractFields)]
    [InlineData(OfficeAIOperation.Parse)]
    public async Task NonReasoningOperationsKeepTheirFullEvidenceBudget(OfficeAIOperation operation) {
        var executor = new SizedExecutor();
        var document = OfficeAIDocument.FromReadResult([1], new OfficeDocumentReadResult {
            Blocks = Enumerable.Range(0, 3).Select(index => new OfficeDocumentBlock { Text = "Fact " + index }).ToArray()
        });
        var result = await new OfficeAIEngine(executor).RunAsync(document, new() {
            Operation = operation, Instruction = "Read the document",
            Fields = operation == OfficeAIOperation.ExtractFields ? [new("total")] : [],
            Limits = new() { MaxRequests = 3, ReservedSynthesisRequests = 3, MaxRequestCharacters = 4096 }
        });
        Assert.Equal(3, result.RequestCount);
        Assert.Equal(3, result.ProcessedEvidenceIds.Count);
        Assert.Empty(result.OmittedEvidenceIds);
        Assert.Equal(OfficeAISynthesisStatus.NotRequired, result.SynthesisStatus);
    }

    [Fact]
    public async Task SourceLimitationsReachEverySynthesisPass() {
        var executor = new SizedExecutor();
        var document = OfficeAIDocument.FromReadResult([1], new OfficeDocumentReadResult {
            Pages = [new() { Number = 1 }, new() { Number = 2 }],
            Blocks = Enumerable.Range(0, 4).Select(index => new OfficeDocumentBlock { Text = "Fact " + index, Location = new() { PageNumber = 1 } }).ToArray(),
            Diagnostics = [new() { Code = "partial-reader", Severity = OfficeDiagnosticSeverity.Warning }]
        });
        var result = await new OfficeAIEngine(executor).RunAsync(document, new() {
            Operation = OfficeAIOperation.Summarize, Instruction = "Summarize", Limits = new() { MaxRequestCharacters = 4096 }
        });
        Assert.Equal(OfficeAISynthesisStatus.Completed, result.SynthesisStatus);
        Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
        int calls = 0;
        foreach (var request in executor.Requests) {
            using var json = JsonDocument.Parse(request.InputJson);
            if (!json.RootElement.TryGetProperty("drafts", out _)) continue;
            calls++;
            var coverage = json.RootElement.GetProperty("coverage");
            Assert.True(coverage.GetProperty("sourceReaderDiagnostics").GetBoolean());
            Assert.Equal(2, Assert.Single(coverage.GetProperty("emptyPages").EnumerateArray()).GetInt32());
        }
        Assert.Equal(3, calls);
    }

    private sealed class SizedExecutor : IOfficeAIExecutor {
        public OfficeAIExecutionFailure? SynthesisFailure { get; init; }
        public string? FailMeasurementAt { get; init; }
        public string MeasurementFailure { get; init; } = "exception";
        public CancellationTokenSource? Cancellation { get; init; }
        public List<OfficeAIExecutionRequest> Requests { get; } = new();
        public OfficeAIExecutionProfile Profile { get; } = new() { Id = "sized", Provider = "fixture", Model = "fixture", IsLocal = true,
            MaxRequestCharacters = 4096 };
        public int MeasureRequestCharacters(OfficeAIExecutionRequest request) {
            using var json = JsonDocument.Parse(request.InputJson);
            if (FailMeasurementAt == (json.RootElement.TryGetProperty("drafts", out _) ? "synthesis" : "planning")) {
                if (MeasurementFailure == "negative") return -1;
                if (MeasurementFailure == "fatal") throw new OutOfMemoryException("fixture resource failure");
                if (MeasurementFailure == "canceled") { Cancellation!.Cancel(); return 0; }
                throw new InvalidOperationException("sensitive transport diagnostic");
            }
            // A transport with fixed-size draft slots plus the literal request ID in its envelope.
            if (json.RootElement.TryGetProperty("drafts", out var drafts))
                return checked(drafts.GetArrayLength() * 2000 + request.RequestId.Length + 54);
            return json.RootElement.GetProperty("evidence").GetArrayLength() > 1 ? 4097 : 1024;
        }
        public Task<OfficeAIExecutionResponse> ExecuteAsync(OfficeAIExecutionRequest request, CancellationToken cancellationToken = default) {
            Requests.Add(request);
            using var json = JsonDocument.Parse(request.InputJson);
            if (SynthesisFailure.HasValue && json.RootElement.TryGetProperty("drafts", out _))
                throw new OfficeAIExecutionException(SynthesisFailure.Value);
            if (json.RootElement.TryGetProperty("drafts", out var drafts))
                return Task.FromResult(new OfficeAIExecutionResponse(JsonSerializer.Serialize(new { claims = new[] {
                    new { text = "Combined facts", sourceClaimIds = drafts.EnumerateArray().Select(draft => draft.GetProperty("id").GetString()).ToArray() }
                } })));
            string operation = json.RootElement.GetProperty("operation").GetString()!;
            if (operation == nameof(OfficeAIOperation.Parse))
                return Task.FromResult(new OfficeAIExecutionResponse("{\"claims\":[],\"fields\":[],\"blocks\":[],\"tables\":[]}"));
            if (operation == nameof(OfficeAIOperation.ExtractFields))
                return Task.FromResult(new OfficeAIExecutionResponse("{\"claims\":[],\"fields\":{\"field1\":{\"status\":\"missing\",\"rawValue\":null,\"evidence\":[]}},\"blocks\":[],\"tables\":[]}"));
            var evidence = json.RootElement.GetProperty("evidence")[0];
            return Task.FromResult(new OfficeAIExecutionResponse(JsonSerializer.Serialize(new {
                claims = new[] { new { text = evidence.GetProperty("text").GetString(), evidence = new[] {
                    new { id = evidence.GetProperty("id").GetString(), quote = evidence.GetProperty("text").GetString() } } } },
                fields = Array.Empty<object>(), blocks = Array.Empty<object>(), tables = Array.Empty<object>()
            })));
        }
    }
}
