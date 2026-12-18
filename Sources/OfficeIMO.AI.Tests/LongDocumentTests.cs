using System.Text;
using System.Text.Json;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.AI.Tests;

public sealed class LongDocumentTests {
    [Theory]
    [InlineData("negative-usage")]
    [InlineData("invalid-executor")]
    public async Task InvalidSynthesisUsageMakesOperationTotalsUnknown(string mode) {
        var result = await new OfficeAIEngine(new Executor { SynthesisMode = mode }).RunAsync(
            Document("North total 42. " + new string('x', 30000), "South total 57. " + new string('y', 30000)),
            Request() with { Operation = OfficeAIOperation.Summarize });
        Assert.Equal(3, result.RequestCount);
        Assert.Equal(OfficeAISynthesisStatus.Incomplete, result.SynthesisStatus);
        Assert.Null(result.InputTokens);
        Assert.Null(result.OutputTokens);
    }

    [Fact]
    public async Task SummaryStopsAfterTheFirstNonReducingPassAndRetainsSupportedDrafts() {
        var executor = new Executor { LargeDrafts = true, SynthesisMode = "shrink-then-stall" };
        var result = await new OfficeAIEngine(executor).RunAsync(Document(new string('a', 50000)), Request() with {
            Operation = OfficeAIOperation.Summarize,
            Limits = new() { MaxRequestCharacters = 12000, MaxRequests = 64, MaxSynthesisPasses = 5 }
        });
        int initialDrafts = 0, stalledDrafts = 0;
        foreach (var request in executor.Requests) {
            using var json = JsonDocument.Parse(request.InputJson);
            if (!json.RootElement.TryGetProperty("drafts", out var drafts)) continue;
            foreach (var draft in drafts.EnumerateArray()) {
                if (draft.GetProperty("text").GetString()!.Length > 4000) initialDrafts++;
                else stalledDrafts++;
            }
        }
        Assert.True(initialDrafts > 2);
        Assert.Equal(initialDrafts, stalledDrafts);
        Assert.Equal(initialDrafts, result.Claims.Count);
        Assert.Contains("synthesis-no-progress", result.Diagnostics);
        Assert.All(result.Claims, claim => Assert.NotEmpty(claim.Citations));
        Assert.Equal(OfficeAISynthesisStatus.Incomplete, result.SynthesisStatus);
        Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
        Assert.Empty(result.OmittedEvidenceIds);
    }

    [Fact]
    public async Task SynthesisOutOfMemoryEscapesWithoutAnotherModelCall() {
        var executor = new Executor { FatalOnCall = 3 };
        await Assert.ThrowsAsync<OutOfMemoryException>(() => new OfficeAIEngine(executor).RunAsync(
            Document("North total 42. " + new string('x', 30000), "South total 57. " + new string('y', 30000)),
            Request() with { Operation = OfficeAIOperation.Summarize }));
        Assert.Equal(3, executor.Requests.Count);
    }

    [Theory]
    [InlineData(OfficeAIOperation.Ask, false)]
    [InlineData(OfficeAIOperation.Ask, true)]
    [InlineData(OfficeAIOperation.Explain, false)]
    [InlineData(OfficeAIOperation.Explain, true)]
    public async Task MultiBatchQuestionsCombineObservationsOrReportInsufficientEvidence(OfficeAIOperation operation, bool empty) {
        var executor = new Executor { EmptyClaims = empty };
        var request = Request() with { Operation = operation };
        var result = await new OfficeAIEngine(executor).RunAsync(Document(new string('a', 110000)), request);
        Assert.True(result.RequestCount > 1);
        Assert.Equal(empty ? OfficeAIResultStatus.InsufficientEvidence : OfficeAIResultStatus.Completed, result.Status);
        Assert.Equal(empty ? OfficeAISynthesisStatus.NotRequired : OfficeAISynthesisStatus.Completed, result.SynthesisStatus);
        Assert.Empty(result.OmittedEvidenceIds);
        var single = await new OfficeAIEngine(new Executor { EmptyClaims = empty }).RunAsync(Document("one batch"), request);
        Assert.Equal(empty ? OfficeAIResultStatus.InsufficientEvidence : OfficeAIResultStatus.Completed, single.Status);
        Assert.Equal(OfficeAISynthesisStatus.NotRequired, single.SynthesisStatus);
    }

    [Fact]
    public async Task OversizedEscapedUnicodeEvidenceRetainsEveryCharacterAndOriginalQuoteOffsets() {
        string source = string.Concat(Enumerable.Repeat("Line \"quoted\" 😀 with tab\tand newline\n", 2000));
        var executor = new Executor();
        OfficeAIResult result = await new OfficeAIEngine(executor).RunAsync(Document(source), Request());
        Assert.Equal(OfficeAIResultStatus.Completed, result.Status);
        Assert.Equal(OfficeAISynthesisStatus.Completed, result.SynthesisStatus);
        Assert.Equal(new[] { "e1" }, result.ProcessedEvidenceIds);
        Assert.Empty(result.OmittedEvidenceIds);
        Assert.True(result.RequestCount > 1);
        Assert.Equal(executor.Requests.Count, result.RequestCount);
        var fragments = executor.Requests.SelectMany(request => {
            using var json = JsonDocument.Parse(request.InputJson);
            if (!json.RootElement.TryGetProperty("evidence", out var evidence)) return Array.Empty<string>();
            return evidence.EnumerateArray().Select(item => item.GetProperty("text").GetString()!).ToArray();
        }).ToArray();
        Assert.Equal(source, string.Concat(fragments));
        Assert.All(fragments, fragment => {
            Assert.False(char.IsLowSurrogate(fragment[0]));
            Assert.False(char.IsHighSurrogate(fragment[^1]));
        });
        Assert.Equal(source.Length, result.ProcessedTextRanges.Sum(range => range.Length));
        int offset = 0;
        foreach (OfficeAIEvidenceRange range in result.ProcessedTextRanges) {
            Assert.Equal(offset, range.Start); offset += range.Length;
        }
        foreach (OfficeAICitation citation in result.Claims.SelectMany(claim => claim.Citations)) {
            Assert.Equal("e1", citation.EvidenceId);
            Assert.Equal(citation.Quote, source.Substring(citation.QuoteStart!.Value, citation.Quote!.Length));
        }
    }

    [Theory]
    [InlineData(OfficeAIOperation.Summarize, "valid", OfficeAISynthesisStatus.Completed)]
    [InlineData(OfficeAIOperation.Summarize, "unknown-id", OfficeAISynthesisStatus.Incomplete)]
    [InlineData(OfficeAIOperation.Summarize, "missing-source", OfficeAISynthesisStatus.Incomplete)]
    [InlineData(OfficeAIOperation.Summarize, "truncated", OfficeAISynthesisStatus.Incomplete)]
    [InlineData(OfficeAIOperation.Ask, "valid", OfficeAISynthesisStatus.Completed)]
    [InlineData(OfficeAIOperation.Ask, "unknown-id", OfficeAISynthesisStatus.Incomplete)]
    [InlineData(OfficeAIOperation.Ask, "missing-source", OfficeAISynthesisStatus.Incomplete)]
    [InlineData(OfficeAIOperation.Ask, "truncated", OfficeAISynthesisStatus.Incomplete)]
    [InlineData(OfficeAIOperation.Explain, "valid", OfficeAISynthesisStatus.Completed)]
    public async Task WholeDocumentReasoningPreservesCitationsAndRejectsInventedOrDroppedSourceClaims(OfficeAIOperation operation, string mode, OfficeAISynthesisStatus expected) {
        var executor = new Executor { SynthesisMode = mode, ExpectedOperation = operation };
        OfficeAIResult result = await new OfficeAIEngine(executor).RunAsync(
            Document("North total 42. " + new string('x', 30000), "South total 57. " + new string('y', 30000)),
            Request() with { Operation = operation });
        Assert.Equal(expected, result.SynthesisStatus);
        Assert.Equal(3, result.RequestCount);
        Assert.Equal(3, result.InputTokens);
        Assert.Equal(6, result.OutputTokens);
        Assert.Equal(new[] { "e1", "e2" }, result.ProcessedEvidenceIds);
        Assert.Empty(result.OmittedEvidenceIds);
        Assert.Equal(new[] { "e1", "e2" }, result.Claims.SelectMany(claim => claim.Citations).Select(citation => citation.EvidenceId).Distinct().ToArray());
        if (expected == OfficeAISynthesisStatus.Completed) {
            Assert.Equal(OfficeAIResultStatus.Completed, result.Status);
            Assert.Equal("Combined regional totals.", Assert.Single(result.Claims).Text);
        } else {
            Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
            Assert.Equal(2, result.Claims.Count);
            Assert.Contains(operation == OfficeAIOperation.Summarize ? "summary-synthesis-incomplete" : "answer-synthesis-incomplete", result.Diagnostics);
        }
    }

    [Theory]
    [InlineData(OfficeAIOperation.Summarize)]
    [InlineData(OfficeAIOperation.Ask)]
    public async Task SynthesisSharesRequestBudgetAndKeepsDraftsWhenNoCallsRemain(OfficeAIOperation operation) {
        var executor = new Executor();
        OfficeAIResult result = await new OfficeAIEngine(executor).RunAsync(
            Document(new string('a', 30000), new string('b', 30000)),
            Request() with { Operation = operation, Limits = new() { MaxRequests = 2 } });
        Assert.Equal(OfficeAISynthesisStatus.Incomplete, result.SynthesisStatus);
        Assert.Equal(2, result.RequestCount);
        Assert.Equal(2, result.Claims.Count);
        Assert.Empty(result.OmittedEvidenceIds);
        Assert.Contains("synthesis-request-budget-exceeded", result.Diagnostics);
    }

    [Theory]
    [InlineData(OfficeAIOperation.Ask)]
    [InlineData(OfficeAIOperation.Explain)]
    [InlineData(OfficeAIOperation.Summarize)]
    public async Task DefaultReserveCombinesProcessedEvidenceAndDisclosesUnseenRemainder(OfficeAIOperation operation) {
        var executor = new Executor();
        var result = await new OfficeAIEngine(executor).RunAsync(
            Document(new string('a', 30000), new string('b', 30000), new string('c', 30000)),
            Request() with { Operation = operation, Limits = new() { MaxRequests = 3 } });
        Assert.Equal(OfficeAISynthesisStatus.Completed, result.SynthesisStatus);
        Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
        Assert.Equal(3, result.RequestCount);
        Assert.Equal(new[] { "e1", "e2" }, result.ProcessedEvidenceIds);
        Assert.Equal(new[] { "e3" }, result.OmittedEvidenceIds);
        Assert.Contains("evidence-budget-exceeded", result.Diagnostics);
        using var synthesis = JsonDocument.Parse(executor.Requests[^1].InputJson);
        var coverage = synthesis.RootElement.GetProperty("coverage");
        Assert.Equal(1, coverage.GetProperty("omittedEvidenceCount").GetInt32());
        Assert.Empty(coverage.GetProperty("emptyPages").EnumerateArray());
        Assert.False(coverage.GetProperty("sourceReaderDiagnostics").GetBoolean());
        Assert.Equal(new[] { "e1", "e2" }, Assert.Single(result.Claims).Citations.Select(c => c.EvidenceId));
    }

    [Fact]
    public async Task CallerCanPreferEvidenceCoverageOverSynthesisReservation() {
        var executor = new Executor();
        var result = await new OfficeAIEngine(executor).RunAsync(
            Document(new string('a', 30000), new string('b', 30000), new string('c', 30000)),
            Request() with { Limits = new() { MaxRequests = 3, ReservedSynthesisRequests = 0 } });
        Assert.Equal(OfficeAISynthesisStatus.Incomplete, result.SynthesisStatus);
        Assert.Equal(3, result.RequestCount);
        Assert.Empty(result.OmittedEvidenceIds);
        Assert.Equal(3, result.Claims.Count);
        Assert.Contains("synthesis-request-budget-exceeded", result.Diagnostics);
    }

    [Fact]
    public async Task HierarchicalSummaryReducesLargeDraftGroupsWithinSharedBudget() {
        var executor = new Executor { LargeDrafts = true };
        OfficeAIResult result = await new OfficeAIEngine(executor).RunAsync(Document(new string('a', 24000)),
            Request() with { Operation = OfficeAIOperation.Summarize, Limits = new() { MaxRequestCharacters = 12000 } });
        Assert.Equal(OfficeAISynthesisStatus.Completed, result.SynthesisStatus);
        Assert.InRange(result.RequestCount, 5, 32);
        Assert.Equal("Combined regional totals.", Assert.Single(result.Claims).Text);
        Assert.Empty(result.OmittedEvidenceIds);
    }

    [Fact]
    public async Task FailedMiddleFragmentDoesNotEraseOtherCoverageOrClaimCompleteOriginalRecord() {
        var executor = new Executor { FailCall = 2 };
        OfficeAIResult result = await new OfficeAIEngine(executor).RunAsync(Document(new string('a', 110000)), Request());
        Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
        Assert.Empty(result.ProcessedEvidenceIds);
        Assert.Equal(new[] { "e1" }, result.OmittedEvidenceIds);
        Assert.Equal(2, result.ProcessedTextRanges.Count);
        Assert.True(result.ProcessedTextRanges[1].Start > result.ProcessedTextRanges[0].Length);
        Assert.Null(result.InputTokens);
    }

    [Theory]
    [InlineData(2)]
    [InlineData(4)]
    public async Task SingleClaimProducingBatchNeedsNoSynthesisEvenWhenOtherBatchesAreEmpty(int budget) {
        var executor = new Executor { EmptyAfterFirstBatch = true };
        var result = await new OfficeAIEngine(executor).RunAsync(Document(new string('a', 30000), new string('b', 30000)),
            Request() with { Operation = OfficeAIOperation.Summarize, Limits = new() { MaxRequests = budget } });
        Assert.Equal(OfficeAIResultStatus.Completed, result.Status);
        Assert.Equal(OfficeAISynthesisStatus.NotRequired, result.SynthesisStatus);
        Assert.Equal(2, result.RequestCount);
        Assert.Single(result.Claims);
        Assert.Equal(new[] { "e1", "e2" }, result.ProcessedEvidenceIds);
        Assert.Empty(result.OmittedEvidenceIds);
    }

    private static OfficeAIRequest Request() => new() { Instruction = "Report all totals." };
    private static OfficeAIDocument Document(params string[] texts) => OfficeAIDocument.FromReadResult(
        Encoding.UTF8.GetBytes(string.Join("\n", texts)), new OfficeDocumentReadResult {
            Blocks = texts.Select(text => new OfficeDocumentBlock { Kind = "paragraph", Text = text }).ToArray()
        });

    private sealed class Executor : IOfficeAIExecutor {
        public string SynthesisMode { get; init; } = "valid";
        public bool LargeDrafts { get; init; }
        public bool EmptyClaims { get; init; }
        public bool EmptyAfterFirstBatch { get; init; }
        public int FailCall { get; init; }
        public int FatalOnCall { get; init; }
        public OfficeAIOperation? ExpectedOperation { get; init; }
        public OfficeAIExecutionProfile Profile { get; } = new() { Id = "bounded", Provider = "fixture", Model = "fixture", IsLocal = true };
        public List<OfficeAIExecutionRequest> Requests { get; } = new();
        public Task<OfficeAIExecutionResponse> ExecuteAsync(OfficeAIExecutionRequest request, CancellationToken cancellationToken = default) {
            Assert.True(request.Instructions.Length + request.InputJson.Length + request.OutputSchema.Length <= Profile.MaxRequestCharacters);
            Requests.Add(request);
            if (Requests.Count == FatalOnCall) throw new OutOfMemoryException("fixture resource failure");
            if (Requests.Count == FailCall) throw new IOException("fixture transport failure");
            using var json = JsonDocument.Parse(request.InputJson);
            string output;
            if (json.RootElement.TryGetProperty("drafts", out var drafts)) {
                if (ExpectedOperation.HasValue) Assert.Equal(ExpectedOperation.Value.ToString(), json.RootElement.GetProperty("operation").GetString());
                if (SynthesisMode == "negative-usage") return Task.FromResult(new OfficeAIExecutionResponse("{}", InputTokens: 1, OutputTokens: -1));
                if (SynthesisMode == "invalid-executor") throw new InvalidDataException("Invalid executor payload");
                if (SynthesisMode == "shrink-then-stall") {
                    output = JsonSerializer.Serialize(new { claims = drafts.EnumerateArray().Select(item => new {
                        text = item.GetProperty("text").GetString()![..4000],
                        sourceClaimIds = new[] { item.GetProperty("id").GetString()! }
                    }) });
                    return Task.FromResult(new OfficeAIExecutionResponse(output));
                }
                string[] ids = drafts.EnumerateArray().Select(item => item.GetProperty("id").GetString()!).ToArray();
                if (SynthesisMode == "unknown-id") ids[0] = "invented";
                if (SynthesisMode == "missing-source") ids = ids.Take(1).ToArray();
                output = JsonSerializer.Serialize(new { claims = new[] { new { text = "Combined regional totals.", sourceClaimIds = ids } } });
            } else {
                var claims = json.RootElement.GetProperty("evidence").EnumerateArray().Where(_ => !EmptyClaims && !(EmptyAfterFirstBatch && Requests.Count > 1)).Select(item => {
                    string text = item.GetProperty("text").GetString()!;
                    string quote = text[..Math.Min(12, text.Length)];
                    return new { text = quote + (LargeDrafts ? new string('z', 6000) : ""), evidence = new[] { new { id = item.GetProperty("id").GetString(), quote } } };
                }).ToArray();
                output = JsonSerializer.Serialize(new { claims, fields = Array.Empty<object>(), blocks = Array.Empty<object>(), tables = Array.Empty<object>() });
            }
            return Task.FromResult(new OfficeAIExecutionResponse(output, IsComplete: !(json.RootElement.TryGetProperty("drafts", out _) && SynthesisMode == "truncated"), InputTokens: 1, OutputTokens: 2));
        }
    }
}
