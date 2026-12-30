using System.Text;
using System.Text.Json;
using OfficeIMO.Tool.Commands.Configuration;
using OfficeIMO.Yaml;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ConfigurationCommandTests : IDisposable {
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "officeimo-config-" + Guid.NewGuid().ToString("N"));

    public ConfigurationCommandTests() => Directory.CreateDirectory(_directory);

    public void Dispose() => Directory.Delete(_directory, recursive: true);

    [Fact]
    public async Task ValidateJsonIdentifiesInvalidSecondYamlDocumentWithSourceLocation() {
        string input = Write("deploy.yaml", "---\nspec:\n  replicas: 2\n---\nspec:\n  replicas: wrong\n");
        string schema = Write("deployment.schema.json", """
            {"properties":{"spec":{"properties":{"replicas":{"type":"integer"}}}}}
            """);

        (int exitCode, string output, string error) = await RunAsync("config", "validate", input, "--schema", schema, "--format", "json");
        Assert.Equal((int)OfficeImoToolExitCode.ValidationFailed, exitCode);
        Assert.Empty(error);
        using JsonDocument report = JsonDocument.Parse(output);
        Assert.Equal("officeimo.config.validation.v1", report.RootElement.GetProperty("schema").GetString());
        JsonElement documents = report.RootElement.GetProperty("documents");
        Assert.True(documents[0].GetProperty("isValid").GetBoolean());
        Assert.False(documents[1].GetProperty("isValid").GetBoolean());
        Assert.Equal(2, documents[1].GetProperty("document").GetInt32());
        JsonElement finding = Assert.Single(documents[1].GetProperty("findings").EnumerateArray());
        Assert.Equal("/spec/replicas", finding.GetProperty("instancePath").GetString());
        Assert.Equal(6, finding.GetProperty("line").GetInt32());
        Assert.Equal(13, finding.GetProperty("column").GetInt32());
    }

    [Theory]
    [InlineData("settings.json", "{\n  \"port\": \"wrong\"}")]
    [InlineData("settings.jsonc", "{ // comment\n  \"port\": \"wrong\",\n}")]
    [InlineData("settings.json5", "{ // comment\n  port:   'wrong'}")]
    public async Task ValidateReadsJsonWithTheSyntaxOfItsExtension(string name, string content) {
        string input = Write(name, content);
        string schema = Write("schema" + Path.GetExtension(name), name.EndsWith(".json", StringComparison.Ordinal)
            ? "{\"properties\":{\"port\":{\"type\":\"integer\"}}}"
            : "{ /* ports */ \"properties\":{\"port\":{\"type\":\"integer\"},},}");

        (int exitCode, string output, _) = await RunAsync("config", "validate", input, "--schema", schema);
        Assert.Equal((int)OfficeImoToolExitCode.ValidationFailed, exitCode);
        Assert.Contains(input + ":2:11: document 1 /port", output, StringComparison.Ordinal);

        Write(name, content.Replace("\"wrong\"", "8080").Replace("'wrong'", "8080"));
        (exitCode, _, _) = await RunAsync("config", "validate", input, "--schema", schema);
        Assert.Equal(0, exitCode);

        (exitCode, _, string error) = await RunAsync("config", "patch", input, "--patch", schema, "--merge", "--write");
        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, exitCode);
        Assert.Contains(".yaml, .yml or .toml", error, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(".json", "{\"ratio\": 3.0}", "{\"ratio\": 4, \"ratio\": 5}")]
    [InlineData(".jsonc", "{\"ratio\": 3.0,} // float", "{\"ratio\": 4, \"ratio\": 5,}")]
    [InlineData(".json5", "{ratio: +3.0}", "{ratio: 4, 'ratio': 5}")]
    public async Task PatchesKeepNumberTextAndRefuseRepeatedNames(string extension, string patch, string repeated) {
        string patchFile = Write("number" + extension, patch), repeatedFile = Write("repeated" + extension, repeated);
        foreach ((string name, string before, string after) in new[] {
            ("app.yaml", "ratio: 1.5\n", "ratio: 3.0\n"),
            ("app.toml", "ratio = 1.5\n", "ratio = 3.0\n")
        }) {
            string input = Write(name, before);
            (int exitCode, _, string error) = await RunAsync("config", "patch", input, "--patch", repeatedFile, "--merge", "--write");
            Assert.NotEqual(0, exitCode);
            Assert.NotEmpty(error);
            Assert.Equal(before, File.ReadAllText(input));

            (exitCode, _, _) = await RunAsync("config", "patch", input, "--patch", patchFile, "--merge", "--write");
            Assert.Equal(0, exitCode);
            Assert.Equal(after, File.ReadAllText(input));
        }
    }

    [Fact]
    public async Task PatchFilesCanHaveComments() {
        string input = Write("app.yaml", "port: 1\n");
        string patch = Write("ports.json5", "// new port\n{port: 0x2, end: '\\x7F',}");

        (int exitCode, _, string error) = await RunAsync("config", "patch", input, "--patch", patch, "--merge", "--write");

        Assert.Equal(string.Empty, error);
        Assert.Equal(0, exitCode);
        using YamlDocument saved = YamlDocument.Load(input);
        Assert.Equal("{\"port\":2,\"end\":\"\u007F\"}", saved.ToJsonData().ToString());
    }

    [Fact]
    public async Task PatchPreviewsThenWritesExactlyTheSameTomlChange() {
        string input = Write("pyproject.toml", "[project]\r\nversion = '1.2.0' # release\r\nname = 'demo'\r\n", byteOrderMark: true);
        string patch = Write("release.patch.json", """
            [{"op":"test","path":"/project/version","value":"1.2.0"},{"op":"replace","path":"/project/version","value":"1.3.0"}]
            """);
        byte[] before = File.ReadAllBytes(input);
        string[] command = ["config", "patch", input, "--patch", patch];

        (int exitCode, string preview, string error) = await RunAsync(command);
        Assert.Equal(0, exitCode);
        Assert.Empty(error);
        Assert.Equal("--- a\n+++ b\n@@ -1,3 +1,3 @@\n [project]\r\n-version = '1.2.0' # release\r\n+version = '1.3.0' # release\r\n name = 'demo'\r\n", preview);
        Assert.Equal(before, File.ReadAllBytes(input));

        (exitCode, string applied, error) = await RunAsync([.. command, "--write"]);
        Assert.Equal(0, exitCode);
        Assert.Empty(error);
        Assert.Equal(preview, applied);
        using var expectedEncoding = new MemoryStream();
        expectedEncoding.Write(Encoding.UTF8.GetPreamble());
        expectedEncoding.Write(Encoding.UTF8.GetBytes("[project]\r\nversion = '1.3.0' # release\r\nname = 'demo'\r\n"));
        Assert.Equal(expectedEncoding.ToArray(), File.ReadAllBytes(input));
    }

    [Fact]
    public async Task PatchWithSchemaLeavesInvalidYamlCandidateUnwritten() {
        string input = Write("values.yaml", "# rollout settings\nreplicaCount: 2\n");
        string patch = Write("scale.patch.json", """{"replicaCount":"two"}""");
        string schema = Write("values.schema.json", """{"properties":{"replicaCount":{"type":"integer"}}}""");
        byte[] before = File.ReadAllBytes(input);

        (int exitCode, string output, string error) =
            await RunAsync("config", "patch", input, "--patch", patch, "--merge", "--schema", schema, "--write");
        Assert.Equal((int)OfficeImoToolExitCode.ValidationFailed, exitCode);
        Assert.Empty(output);
        Assert.Contains("/replicaCount", error, StringComparison.Ordinal);
        Assert.Equal(before, File.ReadAllBytes(input));
    }

    [Fact]
    public async Task ConfigWriteRefusesAConcurrentSameLengthEdit() {
        string input = Write("values.yaml", "replicas: 2\n");
        ConfigurationInputSnapshot snapshot = await ConfigurationInputSnapshot.CaptureAsync(input, 1024, CancellationToken.None);
        byte[] replacement = Encoding.UTF8.GetBytes("replicas: 3\n");

        await Assert.ThrowsAsync<IOException>(() => snapshot.SaveAsync(async (stream, token) => {
            await stream.WriteAsync(replacement, token);
            File.WriteAllText(input, "replicas: 9\n");
        }, CancellationToken.None));
        Assert.Equal("replicas: 9\n", File.ReadAllText(input));
    }

    private string Write(string name, string text, bool byteOrderMark = false) {
        string path = Path.Combine(_directory, name);
        File.WriteAllText(path, text, new UTF8Encoding(byteOrderMark));
        return path;
    }

    private static async Task<(int ExitCode, string Output, string Error)> RunAsync(params string[] args) {
        using var input = new MemoryStream();
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(args, input, output, error);
        return (exitCode, Encoding.UTF8.GetString(output.ToArray()), error.ToString());
    }
}
