using System.Text.Json;
using OfficeIMO.Tool.Agent;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class AgentConversionFormatTests {
    [Theory]
    [InlineData("notes.md", "out.pdf", null, "pdf", "%PDF-")]
    [InlineData("notes.md", "out.markdown", null, "markdown", "# Notes")]
    [InlineData("notes.md", "out.json", "json", "reader-json", "officeimo.document.read-result")]
    [InlineData("data.yaml", "out.json", null, "json", "\"name\": \"one\"")]
    [InlineData("data.toml", "out.json", "json", "json", "\"name\": \"one\"")]
    [InlineData("data.csv", "out.json", "json", "json", "\"name\": \"one\"")]
    [InlineData("data.csv", "out.yaml", null, "yaml", "name: one")]
    [InlineData("data.yaml", "out.json", "reader-json", "reader-json", "officeimo.document.read-result")]
    public async Task FormatFollowsTheOutputExtensionAndJsonMeansTheData(string source, string output, string? format, string written, string content) {
        using var files = new Files();
        AgentConvertResult result = await files.Service.ConvertAsync(files.Path(source), files.Path(output), format);

        Assert.Equal(written, result.Format);
        string text = await File.ReadAllTextAsync(files.Path(output));
        Assert.Contains(content, text);
        Assert.Equal(new FileInfo(files.Path(output)).Length, result.LengthBytes);
        if (written == "json") Assert.DoesNotContain("read-result", text);
    }

    [Theory]
    [InlineData("out.pdf", "markdown")]
    [InlineData("out.md", "pdf")]
    [InlineData("out.txt", "reader-json")]
    [InlineData("out", null)]
    public async Task MismatchedOrMissingExtensionIsRefusedBeforeWriting(string output, string? format) {
        using var files = new Files();
        await Assert.ThrowsAsync<AgentUsageException>(() => files.Service.ConvertAsync(files.Path("notes.md"), files.Path(output), format));
        Assert.False(File.Exists(files.Path(output)));
    }

    [Fact]
    public async Task DataConversionReportsItsFindings() {
        using var files = new Files();
        AgentConvertResult result = await files.Service.ConvertAsync(files.Path("data.yaml"), files.Path("out.json"));
        Assert.NotEmpty(result.Diagnostics!);
        Assert.Equal(result.Diagnostics!.Count, result.DiagnosticCount);
        Assert.Equal(JsonValueKind.String, AgentJson.SerializeToElement(result).GetProperty("diagnostics")[0].GetProperty("severity").ValueKind);
    }

    private sealed class Files : IDisposable {
        private readonly string _root = Directory.CreateTempSubdirectory("officeimo-agent-format-").FullName;
        internal Files() {
            File.WriteAllText(Path("notes.md"), "# Notes");
            File.WriteAllText(Path("data.yaml"), "# comment\nname: one\n");
            File.WriteAllText(Path("data.toml"), "name = \"one\"\n");
            File.WriteAllText(Path("data.csv"), "name\none\n");
            Service = new OfficeImoAgentService(new AgentPathPolicy([_root]));
        }
        internal OfficeImoAgentService Service { get; }
        internal string Path(string name) => System.IO.Path.Combine(_root, name);
        public void Dispose() => Directory.Delete(_root, recursive: true);
    }
}
