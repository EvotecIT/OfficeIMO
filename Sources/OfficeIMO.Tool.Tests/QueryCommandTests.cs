using System.Text;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class QueryCommandTests {
    private static readonly (string Extension, string Content)[] Equivalent = [
        (".yaml", "services:\n  - name: web\n    port: 8080\n    tags: [a, b]\n  - name: api\n    port: \"8080\"\n"),
        (".json", "{\"services\": [{\"name\": \"web\", \"port\": 8080, \"tags\": [\"a\", \"b\"]}, {\"name\": \"api\", \"port\": \"8080\"}]}"),
        (".jsonc", "{\"services\": [ // two\n{\"name\": \"web\", \"port\": 8080, \"tags\": [\"a\", \"b\",]}, {\"name\": \"api\", \"port\": \"8080\"}]}"),
        (".json5", "{services: [{name: 'web', port: 0x1F90, tags: ['a', 'b']}, {name: 'api', port: '8080'}]}"),
        (".toml", "[[services]]\nname = \"web\"\nport = 8080\ntags = [\"a\", \"b\"]\n\n[[services]]\nname = \"api\"\nport = \"8080\"\n")
    ];

    [Theory]
    [InlineData("services[?(@.port == 8080)].tags[-1]", "services[0].tags[1]|string|b")]
    [InlineData("..name", "services[0].name|string|web;services[1].name|string|api")]
    [InlineData("services[*].port", "services[0].port|number|8080;services[1].port|string|8080")]
    [InlineData("services[?(@.name == 'web')]", "services[0]|mapping|{\"name\":\"web\",\"port\":8080,\"tags\":[\"a\",\"b\"]}")]
    public async Task OneQueryReadsYamlJsonAndTomlAlike(string query, string expected) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-query-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            foreach ((string extension, string content) in Equivalent) {
                string file = Path.Combine(directory, "services" + extension);
                File.WriteAllText(file, content);
                using var output = new MemoryStream();
                using var error = new StringWriter();

                int exitCode = await OfficeImoToolApp.RunAsync(["query", file, query, "--format", "json"], Stream.Null, output, error);

                Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
                Assert.Equal(string.Empty, error.ToString());
                using JsonDocument json = JsonDocument.Parse(output.ToArray());
                string actual = string.Join(";", json.RootElement.EnumerateArray().Select(match =>
                    match.GetProperty("path").GetString() + "|" + match.GetProperty("kind").GetString() + "|" +
                    (match.GetProperty("value").ValueKind == JsonValueKind.String ? match.GetProperty("value").GetString() : JsonSerializer.Serialize(match.GetProperty("value")))));
                Assert.True(expected == actual, extension + ": " + actual);
                Assert.All(json.RootElement.EnumerateArray(), match => Assert.True(match.GetProperty("line").GetInt32() > 0, extension));
            }
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task TextOutputPrintsOneLinePerMatchWithItsPosition() {
        string file = Path.Combine(Path.GetTempPath(), "officeimo-query-" + Guid.NewGuid().ToString("N") + ".yaml");
        File.WriteAllText(file, "a:\n  note: \"two\\nlines\"\n  list: [1, 2]\n");
        try {
            using var output = new MemoryStream();
            using var error = new StringWriter();

            int exitCode = await OfficeImoToolApp.RunAsync(["query", file, "a.*"], Stream.Null, output, error);

            Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
            Assert.Equal("a.note\t2:9\ttwo\\nlines\na.list\t3:9\t[1,2]\n", Encoding.UTF8.GetString(output.ToArray()).Replace("\r\n", "\n"));
        } finally {
            File.Delete(file);
        }
    }

    [Theory]
    [InlineData("services[", "malformed at position 9")]
    [InlineData("--format", "--format needs a value")]
    public async Task BadQueriesAndOptionsAreUsageErrors(string argument, string message) {
        string file = Path.Combine(Path.GetTempPath(), "officeimo-query-" + Guid.NewGuid().ToString("N") + ".toml");
        File.WriteAllText(file, "x = 1\n");
        try {
            using var output = new MemoryStream();
            using var error = new StringWriter();

            int exitCode = await OfficeImoToolApp.RunAsync(["query", file, argument], Stream.Null, output, error);

            Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
            Assert.Contains(message, error.ToString(), StringComparison.Ordinal);
            Assert.Equal(0, output.Length);
        } finally {
            File.Delete(file);
        }
    }

    [Theory]
    [InlineData(".json", false)]
    [InlineData(".yaml", true)]
    public async Task JsonInputRejectsYamlSyntax(string extension, bool specifyFormat) {
        string[] options = specifyFormat ? ["--input-format", "json"] : [];
        var result = await QueryAsync(extension, "a: 1", "a", options);

        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, result.ExitCode);
        Assert.Empty(result.Output);
        Assert.Contains("line 1, column 1", result.Error, StringComparison.Ordinal);
    }

    [Fact]
    public async Task JsonQueryAcceptsOneBomWithoutShiftingLocations() {
        const string input = "{\"port\":1}";

        var single = await QueryAsync(".json", "\uFEFF" + input, "port", "--format", "json");

        Assert.Equal((int)OfficeImoToolExitCode.Success, single.ExitCode);
        Assert.Empty(single.Error);
        using var output = JsonDocument.Parse(single.Output);
        JsonElement match = Assert.Single(output.RootElement.EnumerateArray());
        Assert.Equal(1, match.GetProperty("value").GetInt32());
        Assert.Equal(9, match.GetProperty("column").GetInt32());

        var doubled = await QueryAsync(".json", "\uFEFF\uFEFF" + input, "port");

        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, doubled.ExitCode);
        Assert.Empty(doubled.Output);
        Assert.Contains("line 1, column 1", doubled.Error, StringComparison.Ordinal);
    }

    [Fact]
    public async Task JsonQueryDistinguishesAdjacentLargeIntegersAndPreservesTheMatchedValue() {
        const string input = """
            {
              "services": [
                {"port": 18446744073709551614},
                {"port": 18446744073709551615}
              ]
            }
            """;
        var result = await QueryAsync(".json", input, "services[?(@.port == 18446744073709551615)].port", "--format", "json");

        Assert.Equal((int)OfficeImoToolExitCode.Success, result.ExitCode);
        Assert.Empty(result.Error);
        using var output = JsonDocument.Parse(result.Output);
        JsonElement match = Assert.Single(output.RootElement.EnumerateArray());
        Assert.Equal("services[1].port", match.GetProperty("path").GetString());
        Assert.Equal(4, match.GetProperty("line").GetInt32());
        Assert.Equal(14, match.GetProperty("column").GetInt32());
        Assert.Equal("number", match.GetProperty("kind").GetString());
        Assert.Equal(18446744073709551615UL, match.GetProperty("value").GetUInt64());
    }

    [Fact]
    public async Task YamlQueryKeepsExactFiniteDecimalsInsideCollections() {
        const string number = "1.2345678901234567890123456789";
        var result = await QueryAsync(".yaml", "values: { precision: " + number + " }", "values", "--format", "json");

        Assert.Equal((int)OfficeImoToolExitCode.Success, result.ExitCode);
        Assert.Empty(result.Error);
        using var output = JsonDocument.Parse(result.Output);
        JsonElement match = Assert.Single(output.RootElement.EnumerateArray());
        Assert.Equal(number, match.GetProperty("value").GetProperty("precision").GetRawText());
    }

    [Fact]
    public async Task YamlQueryReportsWhereAValueHasNoFaithfulJsonRepresentation() {
        const string input = "values:\n  ? [a, b]\n  : 1\n";
        var result = await QueryAsync(".yaml", input, "values", "--format", "json");

        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, result.ExitCode);
        Assert.Empty(result.Output);
        Assert.Contains("Cannot represent YAML query result 'values' as JSON", result.Error, StringComparison.Ordinal);
        Assert.Contains("2:5", result.Error, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("\"\\uD800\": ok", "*", "json", "path")]
    [InlineData("\"\\uD800\": ok", "*", "text", "path")]
    [InlineData("label: \"\\uD800\"", "label", "text", "value")]
    public async Task YamlQueryRejectsTextThatWouldChangeDuringOutput(string input, string query, string format, string component) {
        var result = await QueryAsync(".yaml", input, query, "--format", format);

        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, result.ExitCode);
        Assert.Empty(result.Output);
        Assert.Contains("Its " + component + " contains an unpaired surrogate.", result.Error, StringComparison.Ordinal);
    }

    private static async Task<(int ExitCode, string Output, string Error)> QueryAsync(string extension, string input, string query, params string[] options) {
        string file = Path.Combine(Path.GetTempPath(), "officeimo-query-" + Guid.NewGuid().ToString("N") + extension);
        File.WriteAllText(file, input);
        try {
            using var output = new MemoryStream();
            using var error = new StringWriter();
            int exitCode = await OfficeImoToolApp.RunAsync(["query", file, query, ..options], Stream.Null, output, error);
            return (exitCode, Encoding.UTF8.GetString(output.ToArray()), error.ToString());
        } finally {
            File.Delete(file);
        }
    }

    [Fact]
    public async Task UnknownExtensionsNeedAnInputFormat() {
        string file = Path.Combine(Path.GetTempPath(), "officeimo-query-" + Guid.NewGuid().ToString("N") + ".conf");
        File.WriteAllText(file, "x = 1\n");
        try {
            using var output = new MemoryStream();
            using var error = new StringWriter();

            Assert.Equal((int)OfficeImoToolExitCode.Usage, await OfficeImoToolApp.RunAsync(["query", file, "x"], Stream.Null, output, error));
            Assert.Equal((int)OfficeImoToolExitCode.Success, await OfficeImoToolApp.RunAsync(["query", file, "x", "--input-format", "toml"], Stream.Null, output, error));
            Assert.Equal("x\t1:5\t1\n", Encoding.UTF8.GetString(output.ToArray()).Replace("\r\n", "\n"));
        } finally {
            File.Delete(file);
        }
    }
}
