using System.Text.Json;
using System.IO.Compression;
using OfficeIMO.Archives;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ArchiveCommandTests : IDisposable {
    private readonly string _directory = Directory.CreateTempSubdirectory("officeimo-archive-").FullName;

    [Fact]
    public async Task ArchiveCommandListsVerifiesAndExtractsTheSameMember() {
        string archive = Path.Combine(_directory, "bundle.tar");
        byte[] content = [1, 2, 3];
        TarArchiveWriter.Create(archive, [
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
        using JsonDocument extraction = await Run("archive", "extract", archive, "--output", output, "--entry", "nested/first.bin");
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
