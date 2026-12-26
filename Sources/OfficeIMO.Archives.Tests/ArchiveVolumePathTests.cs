using System.Security.Cryptography;
using System.Text;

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

        using var inspection = ArchiveReader.Open(paths, new ArchiveReaderOptions { MaxInputBytes = length });
        Assert.Equal(format, inspection.Format);
        Assert.Equal(count, inspection.VolumeCount);
        Assert.Equal(length, inspection.InputLength);
        var member = Assert.Single(inspection.Entries, entry => entry.RawName == memberName);
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify(new[] { member.Ordinal }).Members).Status);

        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions {
            AllowedFormats = new[] { format }, MaxInputBytes = length, IncludeFile = path => path == memberName
        };
        ArchiveExtractionResult result = ArchiveReader.Extract(paths, output.Destination, options);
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
        Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveReader.Open(paths.Take(paths.Length - 1).ToArray()));
    }

    [Theory]
    [InlineData("IndependentZipVolumePrefix/native-classic", "classic.*")]
    [InlineData("IndependentSevenZipEnvelope/native", "*.7z.*")]
    public void ExcludedVolumeFormatIsRejectedBeforeExtraction(string directory, string pattern) {
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.Cab } };

        Assert.Throws<NotSupportedException>(() =>
            ArchiveReader.Extract(FixturePaths(directory, pattern), output.Destination, options));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Theory]
    [InlineData("IndependentZipVolumePrefix/native-classic", "classic.*", "late.bin")]
    [InlineData("IndependentSevenZipEnvelope/native", "*.7z.*", "a-data.bin")]
    [InlineData("IndependentCabinetSets/aligned", "*.cab", "one.bin")]
    [InlineData("IndependentRarLegacy/border", "*.rar", "A.BIN")]
    [InlineData("IndependentRar5", "compressed-split-crc.part*.rar", "a.bin")]
    public void SeekableVolumeStreamsAreReadFromTheirBeginningAndKeepTheirPositions(string directory, string pattern,
        string memberName) {
        MemoryStream[] volumes = FixturePaths(directory, pattern).Select(path => new MemoryStream(File.ReadAllBytes(path))).ToArray();
        foreach (MemoryStream volume in volumes) volume.Position = volume.Length;

        using (ArchiveReader inspection = ArchiveReader.Open(volumes))
            Assert.Contains(inspection.Entries, entry => entry.RawName == memberName);
        Assert.All(volumes, volume => Assert.Equal(volume.Length, volume.Position));

        using var output = new ArchiveFixtures();
        ArchiveReader.Extract(volumes, output.Destination, new ArchiveExtractionOptions { IncludeFile = path => path == memberName });
        Assert.True(File.Exists(Path.Combine(output.Destination, memberName)));
        Assert.All(volumes, volume => Assert.Equal(volume.Length, volume.Position));
    }

    [Fact]
    public void VolumeSetDetectionHonorsThePrefixAllowance() {
        string[] sevenZip = FixturePaths("IndependentSevenZipEnvelope/prefix", "split-case.7z.*");
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(sevenZip));
        using (var output = new ArchiveFixtures()) {
            ArchiveReader.Extract(sevenZip, output.Destination,
                new ArchiveExtractionOptions { MaxPrefixBytes = 70, IncludeFile = path => path == "a-data.bin" });
            Assert.True(File.Exists(Path.Combine(output.Destination, "a-data.bin")));
        }

        using var zip = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, zip, new[] { ArchiveWriteEntry.File("note.txt", Encoding.ASCII.GetBytes("prefixed")) });
        byte[] prefixed = Encoding.ASCII.GetBytes("MZ launcher stub").Concat(zip.ToArray()).ToArray();
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(new[] { new MemoryStream(prefixed) }));
        var options = new ArchiveReaderOptions { MaxPrefixBytes = 64 };
        using (ArchiveReader inspection = ArchiveReader.Open(new Stream[] { new PackageContainerWriterTests.NonSeekablePayload(prefixed) }, options))
            Assert.Equal("note.txt", Assert.Single(inspection.Entries).RawName);
        using (var output = new ArchiveFixtures()) {
            ArchiveReader.Extract(new[] { new MemoryStream(prefixed) }, output.Destination,
                new ArchiveExtractionOptions { MaxPrefixBytes = 64 });
            Assert.Equal("prefixed", File.ReadAllText(Path.Combine(output.Destination, "note.txt")));
        }
    }

    [Theory]
    [InlineData(false)] // A 7z archive whose prefix holds a ZIP signature.
    [InlineData(true)] // A ZIP archive that stores this 7z archive.
    public void VolumeSetDetectionLooksPastSignaturesThatBelongToOtherContent(bool zip) {
        byte[] content = File.ReadAllBytes(Assert.Single(FixturePaths("IndependentSevenZipEnvelope", "lzma2-solid-encoded.7z")));
        byte[] prefix = { (byte)'M', (byte)'Z', (byte)'P', (byte)'K', 3, 4, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 };
        if (zip) {
            using var stored = new MemoryStream();
            TestArchives.Write(ArchiveFormat.Zip, stored, new[] { ArchiveWriteEntry.File("inner.7z", content) },
                new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored });
            content = stored.ToArray();
        }
        byte[] joined = prefix.Concat(content).ToArray();
        // The last part is shorter than the end record of a ZIP.
        byte[][] parts = { joined.Take(20).ToArray(), joined.Skip(20).Take(joined.Length - 30).ToArray(), joined.Skip(joined.Length - 10).ToArray() };
        using var output = new ArchiveFixtures();
        string[] paths = parts.Select((part, index) => Path.Combine(output.Root, "part" + index)).ToArray();
        for (int index = 0; index < paths.Length; index++) File.WriteAllBytes(paths[index], parts[index]);
        IReadOnlyList<Stream> streams = parts.Select(part => (Stream)new MemoryStream(part)).ToArray();
        ArchiveFormatKind expected = zip ? ArchiveFormatKind.Zip : ArchiveFormatKind.SevenZip;

        Assert.Equal(expected, ArchiveVolumes.Detect(paths, 4096, default));
        Assert.Equal(expected, ArchiveVolumes.Detect(ref streams, 4096, long.MaxValue, default));
        // ZIP parts can't have a prefix that their offsets don't count.
        if (zip) return;
        var options = new ArchiveReaderOptions { MaxPrefixBytes = 4096 };
        using (ArchiveReader reader = ArchiveReader.Open(paths, options)) Assert.Contains(reader.Entries, entry => entry.Path == "a-data.bin");
        using (ArchiveReader reader = ArchiveReader.Open(streams, options)) Assert.Contains(reader.Entries, entry => entry.Path == "a-data.bin");
    }

    [Fact]
    public void AnEmptyZipIsAOneVolumeSet() {
        using var zip = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, zip, Array.Empty<ArchiveWriteEntry>());
        Assert.Equal(new byte[] { (byte)'P', (byte)'K', 5, 6 }, zip.ToArray().Take(4).ToArray());

        using (ArchiveReader inspection = ArchiveReader.Open(new[] { new MemoryStream(zip.ToArray()) }))
            Assert.Empty(inspection.Entries);
        using var output = new ArchiveFixtures();
        Assert.Empty(ArchiveReader.Extract(new[] { new MemoryStream(zip.ToArray()) }, output.Destination).Files);
    }

    [Fact]
    public void PrefixScanOfANonseekableVolumeStopsAtTheInputLimit() {
        var input = new PackageContainerWriterTests.NonSeekablePayload(new byte[64 * 1024]);
        var options = new ArchiveReaderOptions { MaxPrefixBytes = 1024 * 1024 * 1024, MaxInputBytes = 4096 };
        var error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(new Stream[] { input }, options));
        Assert.Equal("MaxInputBytes", error.LimitName);
    }

    [Fact]
    public void AStreamListedTwiceKeepsItsOriginalPosition() {
        using var volume = new MemoryStream(Encoding.ASCII.GetBytes("not an archive at all"));
        volume.Position = 3;
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(new Stream[] { volume, volume }));
        Assert.Equal(3, volume.Position);
    }

    private static string[] FixturePaths(string directory, string pattern) =>
        Directory.GetFiles(Path.Combine(AppContext.BaseDirectory, "Fixtures", directory), pattern)
            .OrderBy(path => path, StringComparer.Ordinal).ToArray();
}
