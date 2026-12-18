using System.Text.Json;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.AI.Tests;

public sealed class PageFragmentEvidenceTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PageSelectionUsesItsFragmentTextAndGeometry(bool roundTrip) {
        var source = new OfficeDocumentReadResult { Blocks = new[] { new OfficeDocumentBlock { Id = "source", Text = "Alpha. Beta." } },
            Pages = new[] {
                new OfficeDocumentPage { Number = 1, Blocks = new[] { new OfficeDocumentBlock { Id = "source", Text = "Alpha.", Region = new() { X = 1 } } } },
                new OfficeDocumentPage { Number = 2, Blocks = new[] { new OfficeDocumentBlock { Id = "source", Text = "Beta.", Region = new() { X = 2 } } } }
            } };
        if (roundTrip) source = OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source));
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source);
        Assert.Equal(new[] { "Alpha.", "Beta." }, document.Evidence.Select(item => item.Text));
        Assert.Equal(new double[] { 1, 2 }, document.Evidence.Select(item => item.Region!.X));
        var executor = new Executor();
        var result = await new OfficeAIEngine(executor).RunAsync(document, new() { Instruction = "Read page two", Pages = new[] { 2 } });
        Assert.Equal(OfficeAIResultStatus.Completed, result.Status);
        Assert.Equal("Beta.", Assert.Single(result.Claims).Text);
        Assert.Equal(2, Assert.Single(Assert.Single(result.Claims).Citations).PageNumber);
    }

    private sealed class Executor : IOfficeAIExecutor {
        public OfficeAIExecutionProfile Profile { get; } = new() { Id = "pages", Provider = "fixture", Model = "fixture", IsLocal = true };
        public Task<OfficeAIExecutionResponse> ExecuteAsync(OfficeAIExecutionRequest request, CancellationToken cancellationToken = default) {
            using var input = JsonDocument.Parse(request.InputJson);
            var evidence = Assert.Single(input.RootElement.GetProperty("evidence").EnumerateArray());
            Assert.Equal("Beta.", evidence.GetProperty("text").GetString());
            return Task.FromResult(new OfficeAIExecutionResponse(JsonSerializer.Serialize(new {
                claims = new[] { new { text = "Beta.", evidence = new[] { new { id = evidence.GetProperty("id").GetString(), quote = "Beta." } } } },
                fields = Array.Empty<object>(), blocks = Array.Empty<object>(), tables = Array.Empty<object>()
            })));
        }
    }
}
