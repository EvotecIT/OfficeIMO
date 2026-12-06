using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeIMO.Epub;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Workflows;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class EpubReaderProfileHostTests {
    [Fact]
    public async Task ConvertKoboFlagPublishesACompoundExtensionAndRejectsAnOrdinaryEpubName() {
        string directory = Directory.CreateTempSubdirectory("officeimo-kobo-").FullName;
        try {
            string source = Path.Combine(directory, "source.md");
            await File.WriteAllTextAsync(source, "# Weather\n\nRain is expected.");
            string plain = Path.Combine(directory, "weather.epub"), kobo = Path.Combine(directory, "weather.kepub.epub");
            using var error = new StringWriter();
            Task<int> ConvertAsync(string path) => OfficeImoToolApp.RunAsync(
                ["convert", source, path, "--epub-profile", "kobo"], Stream.Null, Stream.Null, error);

            Assert.Equal((int)OfficeImoToolExitCode.Usage, await ConvertAsync(plain));
            Assert.False(File.Exists(plain));
            error.GetStringBuilder().Clear();
            Assert.True(await ConvertAsync(kobo) == (int)OfficeImoToolExitCode.Success, error.ToString());
            using var output = EpubPublication.Load(kobo);
            string id = output.Spine[0].ManifestId;
            Assert.Contains(output.GetContentXml(id).Descendants(), node => (string?)node.Attribute("class") == "koboSpan");
            Assert.Contains("EPUB_READER_KOBO_MARKUP_ADDED", error.ToString());
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task McpReturnsPerformedAndUncheckedKindleChecksForEpubAndBookProjectInputs(bool projectInput) {
        string directory = Directory.CreateTempSubdirectory("officeimo-stk-").FullName;
        try {
            string source = Path.Combine(directory, projectInput ? "source.oibook" : "source.epub");
            string output = Path.Combine(directory, "kindle.epub");
            BookProject project = BookProject.Create("Weather", "en-GB");
            byte[] expected = project.Export().Bytes;
            await File.WriteAllBytesAsync(source, projectInput ? project.ToProjectBytes() : expected);
            var serverOptions = new StdioClientTransportOptions {
                Name = "officeimo-kindle-profile-test",
                Command = Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? "dotnet",
                Arguments = [typeof(OfficeImoToolApp).Assembly.Location, "mcp", "serve", "--stdio"],
                WorkingDirectory = directory,
                EnvironmentVariables = new Dictionary<string, string?> { [AgentPathPolicy.AllowedRootsEnvironmentVariable] = directory }
            };
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
            await using McpTestServer server = await McpTestServer.StartAsync(serverOptions, timeout.Token);
            CallToolResult result = await server.Client.CallToolAsync("officeimo_convert", new Dictionary<string, object?> {
                ["path"] = source, ["outputPath"] = output, ["format"] = "epub", ["epubProfile"] = "SendToKindle"
            }, cancellationToken: timeout.Token);
            Assert.False(result.IsError, string.Join("\n", result.Content.OfType<TextContentBlock>().Select(block => block.Text)));
            var diagnostics = result.StructuredContent!.Value.GetProperty("workflow").GetProperty("diagnostics").EnumerateArray().ToArray();
            Assert.Contains(diagnostics, item => item.GetProperty("code").GetString() == "send-to-kindle-web-size" &&
                item.GetProperty("message").GetString()!.StartsWith("Passed", StringComparison.Ordinal));
            Assert.Contains(diagnostics, item => item.GetProperty("code").GetString() == "send-to-kindle-service-conversion-and-device-rendering" &&
                item.GetProperty("message").GetString() == "NotChecked");
            Assert.Equal(expected, await File.ReadAllBytesAsync(output));
        } finally { Directory.Delete(directory, recursive: true); }
    }
}
