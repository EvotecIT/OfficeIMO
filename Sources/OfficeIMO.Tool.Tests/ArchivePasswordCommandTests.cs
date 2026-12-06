using System.Security.Cryptography;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ArchivePasswordCommandTests : IDisposable {
    private readonly string _output = Directory.CreateTempSubdirectory("officeimo-archive-password-").FullName;
    private readonly string _variable = "OFFICEIMO_TEST_ARCHIVE_" + Guid.NewGuid().ToString("N");

    [Theory]
    [InlineData("Zip", "aes256-7zip.zip", "correct horse", "text.txt", "005c37fe6bbe2ae8a0ca07694e1285a8b909dbd2c05aa4f42892f7682f8d5cf2")]
    [InlineData("SevenZip", "header-copy.7z", "Orbit!Fixture", "plain.bin", "ce4885b53839cb17a035b034a37621bcb501d95be965a18c707b78827b152c86")]
    [InlineData("SevenZip", "hand-empty-password.7z", "", "payload.bin", "ce4885b53839cb17a035b034a37621bcb501d95be965a18c707b78827b152c86")]
    [InlineData("Rar5", "headers-crc-split.part1.rar", "Archive-fixture-2026", "a.bin", "0efc90fb646394d16e772a86af51b9d2022f9cddb2acce3fa7c2129ecfadd3a4")]
    public async Task NamedEnvironmentPasswordReachesListingVerificationAndExtraction(
        string format, string fixture, string password, string memberName, string plaintextHash) {
        Environment.SetEnvironmentVariable(_variable, password);
        string[] volumes = format == "Rar5" ? Rar5Volumes() : [];
        string[] access = [Fixture(fixture), .. volumes, "--password-env", _variable];

        using JsonDocument listing = await Run(["archive", "list", .. access]);
        Assert.Equal(format, listing.RootElement.GetProperty("format").GetString());
        Assert.Equal(format == "Rar5" ? 4 : 1, listing.RootElement.GetProperty("volumeCount").GetInt32());
        JsonElement listed = listing.RootElement.GetProperty("members").EnumerateArray()
            .Single(member => member.GetProperty("name").GetString() == memberName);
        Assert.True(listed.GetProperty("canRead").GetBoolean());
        string ordinal = listed.GetProperty("ordinal").GetRawText();

        using JsonDocument verification = await Run(["archive", "verify", .. access, "--ordinal", ordinal]);
        JsonElement verified = Assert.Single(verification.RootElement.GetProperty("members").EnumerateArray());
        Assert.Equal(memberName, verified.GetProperty("name").GetString());
        Assert.Equal("Verified", verified.GetProperty("status").GetString());

        string destination = Path.Combine(_output, "extracted");
        using JsonDocument extraction = await Run(["archive", "extract", .. access, "--output", destination, "--entry", memberName]);
        Assert.Equal(memberName, Assert.Single(extraction.RootElement.GetProperty("files").EnumerateArray()).GetString());
        byte[] content = File.ReadAllBytes(Path.Combine(destination, memberName));
        Assert.Equal(plaintextHash, Convert.ToHexStringLower(SHA256.HashData(content)));
        Assert.Single(Directory.EnumerateFiles(destination));
    }

    [Fact]
    public async Task RejectedPasswordLeavesDestinationAbsentAndDoesNotPrintTheValue() {
        const string rejected = "fixture-incorrect-archive-password";
        Environment.SetEnvironmentVariable(_variable, rejected);
        string destination = Path.Combine(_output, "rejected");
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync([
            "archive", "extract", Fixture("headers-crc-split.part1.rar"), .. Rar5Volumes(),
            "--output", destination, "--password-env", _variable
        ], Stream.Null, output, error);

        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, exitCode);
        Assert.Contains("password", error.ToString(), StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(rejected, error.ToString(), StringComparison.Ordinal);
        Assert.Equal(0, output.Length);
        Assert.False(Directory.Exists(destination));
    }

    [Theory]
    [InlineData("missing", "is missing")]
    [InlineData("invalid", "--password-env must be a simple environment-variable name")]
    [InlineData("duplicate", "Invalid archive option")]
    public async Task InvalidPasswordBindingIsAUsageError(string kind, string message) {
        string[] option = kind switch {
            "invalid" => ["--password-env", "bad=name"],
            "duplicate" => ["--password-env", _variable, "--password-env", _variable],
            _ => ["--password-env", _variable]
        };
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(
            ["archive", "list", Fixture("aes256-7zip.zip"), .. option], Stream.Null, output, error);

        Assert.Equal((int)OfficeImoToolExitCode.Usage, exitCode);
        Assert.Contains(message, error.ToString(), StringComparison.Ordinal);
        Assert.Equal(0, output.Length);
    }

    public void Dispose() {
        Environment.SetEnvironmentVariable(_variable, null);
        Directory.Delete(_output, recursive: true);
    }

    private static string[] Rar5Volumes() => [
        "--volume-format", "rar5",
        "--volume", Fixture("headers-crc-split.part2.rar"),
        "--volume", Fixture("headers-crc-split.part3.rar"),
        "--volume", Fixture("headers-crc-split.part4.rar")
    ];

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Archive", "Passwords", name);

    private static async Task<JsonDocument> Run(params string[] args) {
        using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(args, Stream.Null, output, error);
        Assert.True(exitCode == 0, error.ToString());
        return JsonDocument.Parse(output.ToArray());
    }
}
