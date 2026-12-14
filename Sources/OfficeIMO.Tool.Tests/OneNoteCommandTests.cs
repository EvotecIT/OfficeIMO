using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeIMO.OneNote;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Commands.OneNote;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class OneNoteCommandTests {
    private static readonly string Fixture = Path.Combine(AppContext.BaseDirectory, "Fixtures", "OneNote", "testOneNoteEmbeddedWordDoc.one");

    [Fact]
    public async Task CliAndMcpWriteTheEmbeddedFileUnderItsSha256AndReportIt() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-tool-onenote-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string input = Path.Combine(directory, "section.one");
            File.Copy(Fixture, input);
            byte[] original = File.ReadAllBytes(input);
            string cliOutput = Path.Combine(directory, "cli");

            (int exitCode, string output) = await RunAsync("onenote", "extract-files", input, "--output-directory", cliOutput);

            Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
            string written;
            using (JsonDocument json = JsonDocument.Parse(output)) {
                JsonElement root = json.RootElement;
                Assert.Equal("officeimo.onenote.extract-files.v1", root.GetProperty("schema").GetString());
                JsonElement file = Assert.Single(root.GetProperty("files").EnumerateArray());
                Assert.Equal("attachment", file.GetProperty("kind").GetString());
                written = Assert.Single(Directory.GetFiles(cliOutput));
                AssertContentAddressed(written, file);
                Assert.Equal(written, file.GetProperty("outputPath").GetString());
                Assert.Equal(1, root.GetProperty("totals").GetProperty("uniqueFiles").GetInt32());
            }
            Assert.Equal(original, File.ReadAllBytes(input));
            Assert.Equal((int)OfficeImoToolExitCode.Usage, (await RunAsync("onenote", "extract-files", input, "--output-directory", cliOutput, "--include", "pictures")).ExitCode);

            var serverOptions = new StdioClientTransportOptions {
                Name = "officeimo-onenote-test", Command = "dotnet", Arguments = [typeof(OfficeImoToolApp).Assembly.Location, "mcp", "serve", "--stdio"],
                WorkingDirectory = directory,
                EnvironmentVariables = new Dictionary<string, string?> { [AgentPathPolicy.AllowedRootsEnvironmentVariable] = directory }
            };
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(60));
            await using McpTestServer server = await McpTestServer.StartAsync(serverOptions, timeout.Token);
            string mcpOutput = Path.Combine(directory, "mcp");
            CallToolResult result = await server.Client.CallToolAsync("officeimo_extract_onenote_files",
                new Dictionary<string, object?> { ["path"] = input, ["outputDirectory"] = mcpOutput }, cancellationToken: timeout.Token);
            Assert.False(result.IsError, string.Join(" | ", result.Content.OfType<TextContentBlock>().Select(item => item.Text)));
            JsonElement mcpFile = Assert.Single(result.StructuredContent!.Value.GetProperty("files").EnumerateArray());
            string mcpWritten = Assert.Single(Directory.GetFiles(mcpOutput));
            AssertContentAddressed(mcpWritten, mcpFile);
            Assert.Equal(File.ReadAllBytes(written), File.ReadAllBytes(mcpWritten));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task McpExtractionRefusesAnAttachmentFileLinkedOutsideTheAllowedRoots() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-tool-onenote-link-" + Guid.NewGuid().ToString("N"));
        string allowed = Path.Combine(root, "allowed");
        string outside = Path.Combine(root, "outside");
        Directory.CreateDirectory(allowed);
        Directory.CreateDirectory(outside);
        try {
            byte[] payload = Enumerable.Range(0, 4096).Select(index => (byte)index).ToArray();
            var section = new OneNoteSection { Name = "Files" };
            var page = new OneNotePage { Title = "Attachments" };
            page.DirectContent.Add(new OneNoteEmbeddedFile { FileName = "large.bin", Payload = OneNoteBinaryPayload.FromBytes(payload) });
            section.Pages.Add(page);
            string input = Path.Combine(allowed, "Files.one");
            section.Save(input, new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 });
            string attachment = Assert.Single(Directory.GetFiles(Path.Combine(allowed, "Files_onefiles"), "*.onebin"));
            var service = new OfficeImoAgentService(new AgentPathPolicy([allowed]));
            OneNoteFileExtractionResultDto inside = await service.ExtractOneNoteFilesAsync(input, Path.Combine(allowed, "inside"));
            Assert.Equal(payload, File.ReadAllBytes(Assert.Single(inside.Files).OutputPath!));
            string secret = Path.Combine(outside, "secret.bin");
            File.WriteAllBytes(secret, Encoding.UTF8.GetBytes("outside the allowed root"));
            File.Delete(attachment);
            try {
                File.CreateSymbolicLink(attachment, secret);
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or PlatformNotSupportedException) {
                return; // Creating symbolic links needs a privilege this machine does not grant.
            }
            string output = Path.Combine(allowed, "out");

            OneNoteFileExtractionResultDto result = await service.ExtractOneNoteFilesAsync(input, output);

            OneNoteExtractedFileDto file = Assert.Single(result.Files);
            Assert.Null(file.OutputName);
            Assert.NotNull(file.SkipReason);
            Assert.False(Directory.Exists(output) && Directory.EnumerateFiles(output).Any());
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task McpInspectionDoesNotReadAnAttachmentFileLinkedOutsideTheAllowedRoots() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-tool-onenote-inspect-" + Guid.NewGuid().ToString("N"));
        string allowed = Path.Combine(root, "allowed");
        Directory.CreateDirectory(allowed);
        try {
            byte[] inside = Enumerable.Range(0, 4096).Select(index => (byte)index).ToArray();
            byte[] secret = Encoding.ASCII.GetBytes("outside the allowed root");
            var section = new OneNoteSection { Name = "Files" };
            var page = new OneNotePage { Title = "Attachments" };
            page.DirectContent.Add(new OneNoteEmbeddedFile { FileName = "large.bin", Payload = OneNoteBinaryPayload.FromBytes(inside) });
            section.Pages.Add(page);
            string input = Path.Combine(allowed, "Files.one");
            section.Save(input, new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 });
            string attachment = Assert.Single(Directory.GetFiles(Path.Combine(allowed, "Files_onefiles"), "*.onebin"));
            const string linkedAsset = "[large.bin](onenote-page-0001-asset-0001)";
            Assert.Contains(linkedAsset, (await InspectAsync(input, allowed)).Preview ?? string.Empty, StringComparison.Ordinal);

            string outside = Path.Combine(root, "secret.bin");
            File.WriteAllBytes(outside, secret);
            File.Delete(attachment);
            try {
                File.CreateSymbolicLink(attachment, outside);
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or PlatformNotSupportedException) {
                return; // Creating symbolic links needs a privilege this machine does not grant.
            }

            AgentInspectResult inspected = await InspectAsync(input, allowed);

            Assert.DoesNotContain(linkedAsset, inspected.Preview ?? string.Empty, StringComparison.Ordinal);
            Assert.Contains(inspected.Diagnostics, diagnostic => diagnostic.Message.Contains("ONENOTE_EXTERNAL_FILE_REFUSED", StringComparison.Ordinal));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public async Task ExtractionReadsAttachmentsUpToTheFileLimitAndAlwaysCreatesTheOutputFolder() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-tool-onenote-limit-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            var section = new OneNoteSection { Name = "Files" };
            var page = new OneNotePage { Title = "Attachments" };
            page.DirectContent.Add(new OneNoteEmbeddedFile { FileName = "large.bin", Payload = OneNoteBinaryPayload.FromBytes(new byte[4096]) });
            section.Pages.Add(page);
            string input = Path.Combine(directory, "Files.one");
            section.Save(input, new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 });
            long length = OneNoteLoadOptions.DefaultMaxAssetBytes + 1;
            using (var attachment = new FileStream(Assert.Single(Directory.GetFiles(Path.Combine(directory, "Files_onefiles"))), FileMode.Open)) {
                attachment.SetLength(length);
            }
            string output = Path.Combine(directory, "out");
            string empty = Path.Combine(directory, "empty");

            (int exitCode, string json) = await RunAsync("onenote", "extract-files", input, "--output-directory", output);
            (int emptyExitCode, _) = await RunAsync("onenote", "extract-files", input, "--output-directory", empty, "--include", "images");

            Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
            using (JsonDocument document = JsonDocument.Parse(json)) {
                JsonElement file = Assert.Single(document.RootElement.GetProperty("files").EnumerateArray());
                Assert.Equal(length, file.GetProperty("length").GetInt64());
            }
            Assert.Equal(length, new FileInfo(Assert.Single(Directory.GetFiles(output))).Length);
            Assert.Equal((int)OfficeImoToolExitCode.Success, emptyExitCode);
            Assert.True(Directory.Exists(empty));
            Assert.Empty(Directory.GetFiles(empty));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static Task<AgentInspectResult> InspectAsync(string input, string allowed) =>
        new OfficeImoAgentService(new AgentPathPolicy([allowed])).InspectAsync(input);

    private static void AssertContentAddressed(string path, JsonElement file) {
        byte[] bytes = File.ReadAllBytes(path);
        string sha256 = Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant();
        Assert.Equal(sha256, file.GetProperty("sha256").GetString());
        Assert.Equal(bytes.LongLength, file.GetProperty("length").GetInt64());
        Assert.Equal(Path.GetFileName(path), file.GetProperty("outputName").GetString());
        Assert.StartsWith(sha256, Path.GetFileName(path), StringComparison.Ordinal);
    }

    private static async Task<(int ExitCode, string Output)> RunAsync(params string[] args) {
        await using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(args, Stream.Null, output, error);
        return (exitCode, Encoding.UTF8.GetString(output.ToArray()) + error);
    }
}
