using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveVolumePathTests {
    [Theory]
    [InlineData(nameof(ArchiveFormat.Zip), "IndependentZipVolumePrefix/native-classic", "classic.*", 5, "late.bin",
        "25534ec8163182716fd13aa5d729ec9caa21f6a9aff3e79b7adbde89f6d52a51")]
    [InlineData(nameof(ArchiveFormat.SevenZip), "IndependentSevenZipEnvelope/native", "*.7z.*", 24, "a-data.bin",
        "d6ca937b067920d8ac626d8417e0a7d2a4f6be8bf47fcadf6d530cd0a41dce5a")]
    [InlineData(nameof(ArchiveFormat.Cab), "IndependentCabinetSets/aligned", "*.cab", 2, "one.bin",
        "4d04a382649467159a92c3cfab196e80c763c2ffc47c36fe1d7d0a3432a5b4eb")]
    [InlineData(nameof(ArchiveFormat.RarLegacy), "IndependentRarLegacy/border", "*.rar", 2, "A.BIN",
        "34c1a80727ae15dffe7561e73507e4e006e6799867fbb66e273b6deeecee2588")]
    [InlineData(nameof(ArchiveFormat.Rar5), "IndependentRar5", "compressed-split-crc.part*.rar", 4, "a.bin",
        "fa19b87363d03c6d7702b20c00ac6aa8029813b59ac53f57efb9e042d2bf84b6")]
    public void ReadsVerifiesAndExtractsTheSelectedMemberUsingExplicitOrderedPaths(string formatName,
        string directory, string pattern, int count, string memberName, string expectedHash) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        string[] paths = FixturePaths(directory, pattern);
        Assert.Equal(count, paths.Length);
        long length = paths.Sum(path => new FileInfo(path).Length);

        using var inspection = ArchiveInspector.OpenVolumes(paths, new ArchiveInspectionOptions { MaxInputBytes = length });
        Assert.Equal(format, inspection.Format);
        Assert.Equal(count, inspection.VolumeCount);
        Assert.Equal(length, inspection.InputLength);
        var member = Assert.Single(inspection.Entries, entry => entry.RawName == memberName);
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify(new[] { member.Ordinal }).Members).Status);

        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions {
            AllowedFormats = new[] { format }, MaxInputBytes = length, IncludeFile = path => path == memberName
        };
        ArchiveExtractionResult result = ArchiveExtractor.ExtractVolumes(paths, output.Destination, options);
        Assert.Equal(format, result.Format);
        Assert.Equal(length, result.ResourceUsage.InputBytes);
        Assert.Equal(memberName, Assert.Single(result.Files).RelativePath);
        using var content = File.OpenRead(Path.Combine(output.Destination, memberName));
        using var hash = SHA256.Create();
        Assert.Equal(expectedHash, BitConverter.ToString(hash.ComputeHash(content)).Replace("-", string.Empty).ToLowerInvariant());
    }

    [Fact]
    public void ExplicitSevenZipPathsDoNotDiscoverAFinalVolumePresentOnDisk() {
        string[] paths = FixturePaths("IndependentSevenZipEnvelope/native", "*.7z.*");
        Assert.Equal(24, paths.Length);
        Assert.Throws<ArchiveCorruptionException>(() =>
            ArchiveInspector.OpenVolumes(paths.Take(paths.Length - 1).ToArray()));
    }

    [Theory]
    [InlineData("IndependentZipVolumePrefix/native-classic", "classic.*")]
    [InlineData("IndependentSevenZipEnvelope/native", "*.7z.*")]
    public void ExcludedVolumeFormatIsRejectedBeforeExtraction(string directory, string pattern) {
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.Cab } };

        Assert.Throws<NotSupportedException>(() =>
            ArchiveExtractor.ExtractVolumes(FixturePaths(directory, pattern), output.Destination, options));
        Assert.False(Directory.Exists(output.Destination));
    }

    private static string[] FixturePaths(string directory, string pattern) =>
        Directory.GetFiles(Path.Combine(AppContext.BaseDirectory, "Fixtures", directory), pattern)
            .OrderBy(path => path, StringComparer.Ordinal).ToArray();
}
