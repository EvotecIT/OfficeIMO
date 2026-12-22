using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Archives;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ArchiveCommandTests : IDisposable {
    private readonly string _directory = Directory.CreateTempSubdirectory("officeimo-archive-").FullName;

    [Fact]
    public async Task DetectedVolumeFormatRoutesSplitZipListVerifyAndExtract() {
        string fixtures = Path.Combine(AppContext.BaseDirectory, "Fixtures", "Archive", "NativeSplitZip");
        string first = Path.Combine(fixtures, "classic.z01");
        string[] volumes = [
            "--volume", Path.Combine(fixtures, "classic.z02"),
            "--volume", Path.Combine(fixtures, "classic.z03"),
            "--volume", Path.Combine(fixtures, "classic.z04"),
            "--volume", Path.Combine(fixtures, "classic.zip")
        ];

        using JsonDocument listing = await Run(["archive", "list", first, .. volumes]);
        Assert.Equal("Zip", listing.RootElement.GetProperty("format").GetString());
        Assert.Equal(5, listing.RootElement.GetProperty("volumeCount").GetInt32());
        Assert.Equal(new[] { "large.bin", "late.bin" }, listing.RootElement.GetProperty("members").EnumerateArray()
            .Select(member => member.GetProperty("name").GetString()));

        using JsonDocument verified = await Run(["archive", "verify", first, .. volumes, "--ordinal", "1"]);
        JsonElement member = Assert.Single(verified.RootElement.GetProperty("members").EnumerateArray());
        Assert.Equal("late.bin", member.GetProperty("name").GetString());
        Assert.Equal("Verified", member.GetProperty("status").GetString());
        Assert.Contains(nameof(ArchiveIntegrityChecks.Checksum), member.GetProperty("integrityChecks").GetString());

        string output = Path.Combine(_directory, "split-output");
        using JsonDocument extraction = await Run(["archive", "extract", first, .. volumes, "--output-directory", output, "--entry", "late.bin"]);
        Assert.Equal("late.bin", Assert.Single(extraction.RootElement.GetProperty("files").EnumerateArray()).GetString());
        Assert.Equal(6642, extraction.RootElement.GetProperty("totalBytes").GetInt64());
        byte[] content = File.ReadAllBytes(Path.Combine(output, "late.bin"));
        Assert.Equal("25534ec8163182716fd13aa5d729ec9caa21f6a9aff3e79b7adbde89f6d52a51",
            Convert.ToHexStringLower(SHA256.HashData(content)));
        Assert.False(File.Exists(Path.Combine(output, "large.bin")));
    }

    [Fact]
    public async Task ExtractReportsMembersItHadToRename() {
        string archive = Path.Combine(_directory, "repeated.zip");
        using (ZipArchive zip = ZipFile.Open(archive, ZipArchiveMode.Create)) {
            zip.CreateEntry("a.txt");
            zip.CreateEntry("a.txt");
        }
        using JsonDocument extraction = await Run(["archive", "extract", archive, "--output-directory",
            Path.Combine(_directory, "renamed"), "--unsupported-members", "rename"]);
        JsonElement member = Assert.Single(extraction.RootElement.GetProperty("adjustedMembers").EnumerateArray());
        Assert.Equal("a.txt", member.GetProperty("name").GetString());
        Assert.Equal("a (2).txt", member.GetProperty("path").GetString());
    }

    [Fact]
    public async Task ZipPrefixOptInReachesInspectionAndExtraction() {
        string archive = Path.Combine(AppContext.BaseDirectory, "Fixtures", "Archive", "decoy-prefix.zip");
        using var rejectedOutput = new MemoryStream();
        using var error = new StringWriter();
        int rejected = await OfficeImoToolApp.RunAsync(
            ["archive", "list", archive, "--max-zip-prefix-bytes", "192"], Stream.Null, rejectedOutput, error);
        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, rejected);
        Assert.Equal(0, rejectedOutput.Length);

        using JsonDocument listing = await Run("archive", "list", archive, "--max-zip-prefix-bytes", "193");
        Assert.Equal("late.bin", Assert.Single(listing.RootElement.GetProperty("members").EnumerateArray()).GetProperty("name").GetString());

        string output = Path.Combine(_directory, "prefix-output");
        using JsonDocument extracted = await Run(
            "archive", "extract", archive, "--max-zip-prefix-bytes", "193", "--output-directory", output);
        Assert.Equal("late.bin", Assert.Single(extracted.RootElement.GetProperty("files").EnumerateArray()).GetString());
        Assert.Equal(6642, new FileInfo(Path.Combine(output, "late.bin")).Length);
    }

    [Fact]
    public async Task ArchiveCommandListsVerifiesAndExtractsTheSameMember() {
        string archive = Path.Combine(_directory, "bundle.tar");
        byte[] content = [1, 2, 3];
        TestArchives.Write(ArchiveFormat.Tar, archive, [
            ArchiveWriteEntry.Directory("nested"),
            ArchiveWriteEntry.File("nested/first.bin", content),
            ArchiveWriteEntry.File("nested/second.bin", [4, 5])
        ]);

        using JsonDocument listing = await Run("archive", "list", archive);
        Assert.Equal("Tar", listing.RootElement.GetProperty("format").GetString());
        var members = listing.RootElement.GetProperty("members");
        Assert.Equal(3, members.GetArrayLength());
        Assert.Equal("nested/first.bin", members[1].GetProperty("name").GetString());
        string ordinal = members[1].GetProperty("ordinal").GetRawText();

        using JsonDocument verified = await Run("archive", "verify", archive, "--ordinal", ordinal);
        JsonElement member = Assert.Single(verified.RootElement.GetProperty("members").EnumerateArray());
        Assert.Equal("Verified", member.GetProperty("status").GetString());
        Assert.Equal("Structure", member.GetProperty("integrityChecks").GetString());

        string output = Path.Combine(_directory, "output");
        using JsonDocument extraction = await Run("archive", "extract", archive, "--output-directory", output, "--entry", "nested/first.bin");
        Assert.Equal(3, extraction.RootElement.GetProperty("totalBytes").GetInt64());
        Assert.Equal(content, File.ReadAllBytes(Path.Combine(output, "nested", "first.bin")));
        Assert.False(File.Exists(Path.Combine(output, "nested", "second.bin")));
    }

    [Theory]
    [InlineData(false, 0, "Verified")]
    [InlineData(true, 1, "Invalid")]
    public async Task DefaultZipVerificationChecksDirectoryRecords(bool directoryHasContent, int expectedExitCode, string status) {
        string archive = Path.Combine(_directory, "bundle.zip");
        using (var zip = ZipFile.Open(archive, ZipArchiveMode.Create)) {
            using (Stream directory = zip.CreateEntry("nested/").Open()) {
                if (directoryHasContent) directory.WriteByte(42);
            }
            using Stream file = zip.CreateEntry("nested/first.bin").Open();
            file.WriteByte(1);
        }

        using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(["archive", "verify", archive], Stream.Null, output, error);
        Assert.Equal(expectedExitCode, exitCode);
        using JsonDocument result = JsonDocument.Parse(output.ToArray());
        var members = result.RootElement.GetProperty("members");
        Assert.Equal(2, members.GetArrayLength());
        Assert.Equal("nested/", members[0].GetProperty("name").GetString());
        Assert.Equal(status, members[0].GetProperty("status").GetString());
        Assert.Equal("Verified", members[1].GetProperty("status").GetString());
    }

    public void Dispose() => Directory.Delete(_directory, recursive: true);

    private static async Task<JsonDocument> Run(params string[] args) {
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(args, Stream.Null, output, error);
        Assert.True(exitCode == 0, error.ToString());
        return JsonDocument.Parse(output.ToArray());
    }
}
