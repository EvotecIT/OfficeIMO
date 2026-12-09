using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipDeflateTests {
    [Theory]
    [InlineData("native-solid-deflate.7z", ArchiveCompression.Deflate)]
    [InlineData("native-solid-deflate64.7z", ArchiveCompression.Deflate64)]
    public void ReadsAndVerifiesNativeSolidFolders(string name, ArchiveCompression method) {
        byte[] source = Fixture(name);
        string[] names = { "a.bin", "b.bin" };
        IReadOnlyList<ArchiveMemberData> members = ArchiveFormatReader.ReadSevenZip(source);
        Assert.Equal(names, members.Select(member => member.RelativePath));

        using var stream = new MemoryStream(source, writable: false);
        using var inspection = ArchiveInspector.Open(stream);
        Assert.All(inspection.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        for (int index = 0; index < names.Length; index++) {
            byte[] expected = Fixture("native-" + names[index]);
            Assert.Equal(expected, members[index].Data);
            Assert.Equal(method, inspection.Entries[index].Compression);
            using var copy = new MemoryStream();
            inspection.CopyTo(index, copy);
            Assert.Equal(expected, copy.ToArray());
        }
    }

    [Theory]
    [InlineData("stored-nonzero-alignment.7z", "AB")]
    [InlineData("fixed-nonzero-final-pad.7z", "A")]
    [InlineData("fixed-explicit-empty-properties.7z", "A")]
    [InlineData("dynamic-one-literal-no-distances.7z", "A")]
    [InlineData("dynamic-single-distance-code.7z", "A")]
    [InlineData("fixed-empty.7z", "")]
    public void ReadsExactRawDeflateFraming(string name, string expected) {
        Assert.Equal(expected, Encoding.ASCII.GetString(Assert.Single(ArchiveFormatReader.ReadSevenZip(Fixture(name))).Data));
    }

    [Fact]
    public void Deflate64ReadsTheMaximumDistanceAndMaximumExtendedLength() {
        byte[] distant = Assert.Single(ArchiveFormatReader.ReadSevenZip(Fixture("deflate64-dynamic-distance-65536.7z"))).Data;
        using var sha = SHA256.Create();
        Assert.Equal(65539, distant.Length);
        Assert.Equal("23ca3ae2697864c9c10530d7d4aa3810d56a09ab2fd70e78086d3509c40eac6d",
            BitConverter.ToString(sha.ComputeHash(distant)).Replace("-", "").ToLowerInvariant());
        byte[] repeated = Assert.Single(ArchiveFormatReader.ReadSevenZip(Fixture("deflate64-length-65538.7z"))).Data;
        Assert.Equal(65539, repeated.Length);
        Assert.All(repeated, value => Assert.Equal((byte)'Z', value));
    }

    [Fact]
    public void Deflate64WindowLimitAppliesToASelectedNativeSolidMember() {
        byte[] source = Fixture("native-far-deflate64.7z");
        var options = new ArchiveMemberReadOptions { IncludeFile = path => path == "far-b.bin", MaxWindowBytes = 65535 };
        var failure = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveFormatReader.ReadSevenZip(source, options));
        Assert.Equal(nameof(ArchiveMemberReadOptions.MaxWindowBytes), failure.LimitName);

        options.MaxWindowBytes = 65536;
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadSevenZip(source, options));
        Assert.Equal(Fixture("native-far-b.bin"), member.Data);
    }

    [Theory]
    [InlineData("fixed-trailing-zero.7z")]
    [InlineData("fixed-concatenated.7z")]
    [InlineData("fixed-truncated-final.7z")]
    [InlineData("fixed-empty-with-trailing-zero.7z")]
    [InlineData("fixed-empty-declaration-nonempty-payload.7z")]
    [InlineData("fixed-size-small-matching-prefix-crc.7z")]
    [InlineData("fixed-size-large.7z")]
    [InlineData("deflate-reject-distance-code-30.7z")]
    [InlineData("dynamic-hdist-32-unused.7z")]
    public void RejectsMalformedOrInexactDeflateEvenIfTheDeclaredPrefixIsAvailable(string name) {
        byte[] source = Fixture(name);
        var failure = Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ReadSevenZip(source));
        Assert.Equal(32, failure.Offset);
        using var output = new ArchiveFixtures();
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(output.Package(source), output.Destination));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void ASelectedSubstreamCanStartInTheMiddleOfAnOverlappingMatch() {
        byte[] source = Fixture("fixed-cross-block-solid.7z");
        var options = new ArchiveMemberReadOptions { IncludeFile = path => path == "b.bin" };
        Assert.Equal("AAAAAA", Encoding.ASCII.GetString(Assert.Single(ArchiveFormatReader.ReadSevenZip(source, options)).Data));
    }

    [Theory]
    [InlineData("fixed-cross-block-bad-substream.7z", "a.bin", "member")]
    [InlineData("fixed-bad-folder-crc.7z", "payload.bin", "folder")]
    [InlineData("fixed-bad-pack-crc.7z", "payload.bin", "packed stream")]
    public void ChecksEveryDeclaredCrcBeforePublishingTheSelection(string name, string selected, string scope) {
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { IncludeFile = path => path == selected };
        var error = Assert.Throws<ArchiveCorruptionException>(() =>
            ArchiveExtractor.Extract(output.Package(Fixture(name)), output.Destination, options));
        Assert.Contains(scope + " checksum", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void DeflateRejectsNonemptyCoderProperties() {
        using var source = new MemoryStream(Fixture("fixed-nonempty-properties.7z"), writable: false);
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ListSevenZip(source));
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipDeflate", name));
}
