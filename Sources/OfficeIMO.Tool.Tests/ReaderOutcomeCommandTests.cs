using System.IO.Compression;
using System.Text.Json;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Subtitles;
using OfficeIMO.Tool.Commands.Reader;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ReaderOutcomeCommandTests {
    private const string Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=";

    [Fact]
    public async Task MarkdownReadReportsMissingTextOnStderr() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string source = Path.Combine(temporary.Path, "page.png");
        await File.WriteAllBytesAsync(source, Convert.FromBase64String(Png));

        await using var standardOutput = new MemoryStream();
        using var standardError = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(["reader", "read", source], Stream.Null, standardOutput, standardError);

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        Assert.Contains("needs-ocr", standardError.ToString(), StringComparison.Ordinal);
        Assert.DoesNotContain("needs-ocr", Encoding.UTF8.GetString(standardOutput.ToArray()), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("not a cue\n\n1\n00:00:01,000 --> 00:00:02,000\nKept\n", "partial", "subtitle-invalid-block")]
    [InlineData("1\n00:00:01,000 --> 00:00:02,000\n{long}\n", "read", "content-split")]
    public void OnlySubtitlesWithLostCuesAreReportedAsPartial(string subtitles, string expectedStatus, string expectedCode) {
        subtitles = subtitles.Replace("{long}", string.Concat(Enumerable.Repeat("word ", 300)));

        OfficeDocumentReadResult document = new OfficeDocumentReaderBuilder().AddSubtitleHandler().Build()
            .ReadDocument(Encoding.UTF8.GetBytes(subtitles), "clip.srt", new ReaderOptions { MaxChars = 256 });

        Assert.Contains(document.Diagnostics, diagnostic => diagnostic.Code == expectedCode);
        Assert.Equal(expectedStatus, ReaderToolExtraction.FromDocument(document).Status);
    }

    [Fact]
    public async Task ResilientFolderExportsReadableInputsAndReportsOmissions() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        string outputRoot = Path.Combine(temporary.Path, "output");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "01-record.md"), "# Kept");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "02-damaged.docx"), "Not an Office package.");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "03-unknown.no-reader-test"), "Unregistered.");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "04-large.md"), new string('x', 128));
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "05-tail.md"), "# Tail");

        await using var standardOutput = new MemoryStream();
        using var standardError = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync([
            "reader", "folder", inputRoot, "--output-directory", outputRoot, "--target", "json",
            "--continue-on-error", "--max-total-bytes", "64"
        ], Stream.Null, standardOutput, standardError);

        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exitCode);
        using JsonDocument report = JsonDocument.Parse(standardOutput.ToArray());
        Assert.Equal("officeimo.reader.folder-report.v1", report.RootElement.GetProperty("schema").GetString());
        Assert.False(report.RootElement.GetProperty("isComplete").GetBoolean());
        var items = report.RootElement.GetProperty("items").EnumerateArray()
            .ToDictionary(item => item.GetProperty("path").GetString()!);
        Assert.Equal(5, items.Count);
        Assert.Equal("exported", Status("01-record.md"));
        Assert.Equal("read-error", Status("02-damaged.docx"));
        Assert.False(string.IsNullOrEmpty(items["02-damaged.docx"].GetProperty("errorCode").GetString()));
        Assert.Equal("unsupported-format", Status("03-unknown.no-reader-test"));
        Assert.Equal("byte-limit", Status("04-large.md"));
        Assert.Equal("exported", Status("05-tail.md"));
        Assert.Contains("Kept", await File.ReadAllTextAsync(Path.Combine(outputRoot, "01-record.md.reader.json")), StringComparison.Ordinal);
        Assert.Contains("Tail", await File.ReadAllTextAsync(Path.Combine(outputRoot, "05-tail.md.reader.json")), StringComparison.Ordinal);
        Assert.Equal(2, Directory.GetFiles(outputRoot).Length);

        string? Status(string path) => items[path].GetProperty("status").GetString();
    }

    [Fact]
    public async Task FolderReportsPartialArchiveWhenOneMemberCannotBeParsedAndAnotherExceedsDepth() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        string outputRoot = Path.Combine(temporary.Path, "output");
        using (ZipArchive archive = ZipFile.Open(Path.Combine(inputRoot, "records.zip"), ZipArchiveMode.Create)) {
            await WriteEntryAsync(archive, "record.txt", "Retained archive text.");
            await WriteEntryAsync(archive, "damaged.docx", "This member is not a Word package.");
            await WriteEntryAsync(archive, string.Join('/', Enumerable.Repeat("deep", 24)) + "/omitted.txt",
                "This member is outside the traversal depth.");
        }

        await using var standardOutput = new MemoryStream();
        using var standardError = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync([
            "reader", "folder", inputRoot, "--output-directory", outputRoot, "--continue-on-error"
        ], Stream.Null, standardOutput, standardError);

        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exitCode);
        using JsonDocument report = JsonDocument.Parse(standardOutput.ToArray());
        Assert.False(report.RootElement.GetProperty("isComplete").GetBoolean());
        JsonElement item = Assert.Single(report.RootElement.GetProperty("items").EnumerateArray());
        Assert.Equal("exported", item.GetProperty("status").GetString());
        Assert.Equal("partial", item.GetProperty("extraction").GetProperty("status").GetString());
        var codes = item.GetProperty("diagnosticCodes").EnumerateArray().Select(code => code.GetString()).ToArray();
        Assert.Contains("parse-failed", codes);
        Assert.Contains("archive-content-omitted", codes);
        Assert.Contains("Retained archive text.", await File.ReadAllTextAsync(Path.Combine(outputRoot, "records.zip.md")),
            StringComparison.Ordinal);

        static async Task WriteEntryAsync(ZipArchive archive, string name, string content) {
            using var writer = new StreamWriter(archive.CreateEntry(name).Open());
            await writer.WriteAsync(content);
        }
    }

    [Fact]
    public async Task FolderKeepsNativeWordReadCompleteWhenLogoIsAnOptionalOcrCandidate() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        string outputRoot = Path.Combine(temporary.Path, "output");
        string logo = Path.Combine(temporary.Path, "logo.png");
        await File.WriteAllBytesAsync(logo, Convert.FromBase64String(Png));
        using (WordDocument document = WordDocument.Create(Path.Combine(inputRoot, "policy.docx"))) {
            document.AddParagraph("Native operating policy");
            document.AddParagraph("Organization logo").AddImage(logo);
            document.Save();
        }

        await using var standardOutput = new MemoryStream();
        using var standardError = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync([
            "reader", "folder", inputRoot, "--output-directory", outputRoot, "--continue-on-error"
        ], Stream.Null, standardOutput, standardError);

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        using JsonDocument report = JsonDocument.Parse(standardOutput.ToArray());
        Assert.True(report.RootElement.GetProperty("isComplete").GetBoolean());
        JsonElement extraction = Assert.Single(report.RootElement.GetProperty("items").EnumerateArray()).GetProperty("extraction");
        Assert.Equal("read", extraction.GetProperty("status").GetString());
        Assert.Equal(1, extraction.GetProperty("ocrCandidateCount").GetInt32());
        Assert.False(extraction.TryGetProperty("needsOcr", out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FullByteAllowanceStillAdmitsTrailingEmptyFiles(bool resilient) {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        string outputRoot = Path.Combine(temporary.Path, "output");
        await File.WriteAllBytesAsync(Path.Combine(inputRoot, "01-one.txt"), [(byte)'x']);
        await File.WriteAllBytesAsync(Path.Combine(inputRoot, "02-empty.txt"), []);

        var arguments = new List<string> {
            "reader", "folder", inputRoot, "--output-directory", outputRoot, "--max-total-bytes", "1"
        };
        if (resilient) arguments.Add("--continue-on-error");
        await using var standardOutput = new MemoryStream();
        using var standardError = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(arguments.ToArray(), Stream.Null, standardOutput, standardError);

        Assert.Equal((int)OfficeImoToolExitCode.Success, exitCode);
        Assert.True(File.Exists(Path.Combine(outputRoot, "01-one.txt.md")));
        Assert.True(File.Exists(Path.Combine(outputRoot, "02-empty.txt.md")));
    }

    [Fact]
    public async Task ResilientFolderReportsAnUnsafeIndividualDestinationAndExportsItsNeighbor() {
        if (OperatingSystem.IsWindows()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        string outputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "output")).FullName;
        string protectedFolder = Directory.CreateDirectory(Path.Combine(inputRoot, "protected")).FullName;
        string sourceFolder = Directory.CreateDirectory(Path.Combine(inputRoot, "linked")).FullName;
        await File.WriteAllTextAsync(Path.Combine(sourceFolder, "blocked.txt"), "Keep this source intact.");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "neighbor.txt"), "Export this neighbor.");
        Directory.CreateSymbolicLink(Path.Combine(outputRoot, "linked"), protectedFolder);

        await using var standardOutput = new MemoryStream();
        using var standardError = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync([
            "reader", "folder", inputRoot, "--output-directory", outputRoot, "--continue-on-error"
        ], Stream.Null, standardOutput, standardError);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        using JsonDocument report = JsonDocument.Parse(standardOutput.ToArray());
        var items = report.RootElement.GetProperty("items").EnumerateArray()
            .ToDictionary(item => item.GetProperty("path").GetString()!);
        Assert.Equal("output-error", items[Path.Combine("linked", "blocked.txt")].GetProperty("status").GetString());
        Assert.Equal("exported", items["neighbor.txt"].GetProperty("status").GetString());
        Assert.Empty(Directory.GetFiles(protectedFolder));
        Assert.Contains("Export this neighbor.", await File.ReadAllTextAsync(Path.Combine(outputRoot, "neighbor.txt.md")),
            StringComparison.Ordinal);
    }

    [Fact]
    public async Task ResilientFolderRefusesOverwriteAndContinuesPublishingOtherDocuments() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string inputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "input")).FullName;
        string outputRoot = Directory.CreateDirectory(Path.Combine(temporary.Path, "output")).FullName;
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "original.txt"), "New text");
        await File.WriteAllTextAsync(Path.Combine(inputRoot, "other.txt"), "Other text");
        string occupied = Path.Combine(outputRoot, "original.txt.md");
        await File.WriteAllTextAsync(occupied, "Existing");

        await using var standardOutput = new MemoryStream();
        using var standardError = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync([
            "reader", "folder", inputRoot, "--output-directory", outputRoot, "--continue-on-error", "--concurrency", "2"
        ], Stream.Null, standardOutput, standardError);

        Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, exitCode);
        using JsonDocument report = JsonDocument.Parse(standardOutput.ToArray());
        var items = report.RootElement.GetProperty("items").EnumerateArray()
            .ToDictionary(item => item.GetProperty("path").GetString()!);
        Assert.Equal("output-error", items["original.txt"].GetProperty("status").GetString());
        Assert.False(items["original.txt"].TryGetProperty("outputPath", out _));
        Assert.Equal("exported", items["other.txt"].GetProperty("status").GetString());
        Assert.Equal("Existing", await File.ReadAllTextAsync(occupied));
        Assert.Contains("Other text", await File.ReadAllTextAsync(Path.Combine(outputRoot, "other.txt.md")), StringComparison.Ordinal);
    }
}
