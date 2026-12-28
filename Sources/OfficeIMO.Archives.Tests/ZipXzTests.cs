using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Tests;

public sealed class ZipXzTests {
    [Theory]
    [InlineData("native-seek")]
    [InlineData("native-stream-utf8")]
    [InlineData("authored-classic-unsigned")]
    [InlineData("authored-member-zip64")]
    [InlineData("authored-archive-zip64")]
    [InlineData("authored-zip64-local-sized")]
    [InlineData("authored-zip64-unsigned")]
    [InlineData("authored-seek-check-none")]
    [InlineData("authored-seek-crc64")]
    [InlineData("authored-seek-sha256")]
    [InlineData("authored-seek-delta")]
    [InlineData("authored-seek-x86")]
    [InlineData("authored-multiblock")]
    public void VerifiesAndCopiesIndependentXzMembers(string fixture) {
        using var source = new MemoryStream(Fixture(fixture + ".zip"), writable: false);
        using var inspection = ArchiveReader.Open(source);
        string[] names = fixture switch {
            "native-seek" => new[] { "following.bin", "member.bin" },
            "native-stream-utf8" => new[] { "żółć.txt" },
            _ => new[] { "member.bin" }
        };

        Assert.Equal(names, inspection.Entries.Select(entry => entry.RawName));
        Assert.All(inspection.Verify().Members, outcome => {
            Assert.Equal(ArchiveVerificationStatus.Verified, outcome.Status);
            Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, outcome.IntegrityChecks);
        });
        foreach (var entry in inspection.Entries) {
            Assert.Equal(ArchiveCompression.Xz, entry.Compression);
            Assert.Equal((ushort)95, entry.RawCompression);
            using var output = new MemoryStream();
            inspection.CopyTo(entry.Ordinal, output);
            string expected = entry.RawName == "żółć.txt" ? "following.bin" : entry.RawName;
            Assert.Equal(Fixture(expected), output.ToArray());
        }
    }

    [Theory]
    [InlineData("bad-descriptor-crc")]
    [InlineData("bad-descriptor-expanded")]
    [InlineData("bad-descriptor-packed")]
    [InlineData("bad-outer-crc")]
    [InlineData("bad-outer-size")]
    [InlineData("bad-xz-block-crc")]
    [InlineData("bad-xz-footer-crc")]
    [InlineData("bad-xz-header-crc")]
    [InlineData("concatenated-streams")]
    [InlineData("inter-stream-padding")]
    [InlineData("local-method14")]
    [InlineData("trailing-nonzero")]
    [InlineData("trailing-one-byte")]
    [InlineData("trailing-stream-padding")]
    [InlineData("truncated-xz")]
    public void ReportsInconsistentZipOrXzFraming(string control) {
        using var source = new MemoryStream(Fixture("control-" + control + ".zip"), writable: false);
        using var inspection = ArchiveReader.Open(source);
        Assert.Equal(ArchiveVerificationStatus.Invalid, Assert.Single(inspection.Verify().Members).Status);
    }

    [Fact]
    public void AnEmptyMemberStoredAsAnEmptyXzStreamIsRead() {
        using var inspection = ArchiveReader.Open(new MemoryStream(Fixture("control-empty-xz-stream.zip"), writable: false));
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify().Members).Status);
        Assert.Empty(Assert.Single(inspection.ReadFiles()).Bytes.ToArray());
    }

    [Fact]
    public void LzmaFlagsDoNotSelectACompatibleXzMember() {
        using var source = new MemoryStream(Fixture("control-lzma-flag-bit1.zip"), writable: false);
        using var inspection = ArchiveReader.Open(source);
        var outcome = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Unsupported, outcome.Status);
        Assert.Equal("ZIP_FLAGS", outcome.Code);
    }

    [Fact]
    public void LateOuterCrcFailureDoesNotPublishVerifiedCopy() {
        using var source = new MemoryStream(Fixture("control-bad-outer-crc.zip"), writable: false);
        using var inspection = ArchiveReader.Open(source);
        using var destination = new MemoryStream();
        destination.WriteByte(0x5b);
        Assert.Throws<OfficeInvalidFileException>(() => inspection.CopyTo(0, destination));
        Assert.Equal(new byte[] { 0x5b }, destination.ToArray());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WritesDeterministicXzAndStoresEmptyMembers(bool descriptors) {
        byte[] plain = Fixture("member.bin");
        byte[] archive = Write(descriptors, plain, 17);
        Assert.Equal(archive, Write(descriptors, plain, 509));
        Assert.Equal(20, BitConverter.ToUInt16(archive, 4));
        Assert.Equal(descriptors ? 0x0808 : 0x0800, BitConverter.ToUInt16(archive, 6));
        Assert.Equal(95, BitConverter.ToUInt16(archive, 8));

        using var source = new MemoryStream(archive, writable: false);
        using var inspection = ArchiveReader.Open(source);
        Assert.Equal(new[] { ArchiveCompression.Xz, ArchiveCompression.Stored, ArchiveCompression.Stored },
            inspection.Entries.Select(entry => entry.Compression));
        Assert.Equal(new[] { (long)plain.Length, 0, 0 }, inspection.Entries.Select(entry => entry.Length));
        var entries = ArchiveFormatReader.ReadZip(archive);
        Assert.Collection(entries,
            empty => { Assert.Equal("known-empty.bin", empty.RelativePath); Assert.Empty(empty.Data); },
            empty => { Assert.Equal("streamed-empty.bin", empty.RelativePath); Assert.Empty(empty.Data); },
            content => { Assert.Equal("żółć.txt", content.RelativePath); Assert.Equal(plain, content.Data); });
    }

    [Fact]
    public void UnsupportedXzProfileLeavesTheStoredSiblingVerifiable() {
        byte[] archive = Fixture("control-powerpc-profile.zip");
        // Replace the now-supported PowerPC ID with an unknown filter and repair the XZ block header CRC.
        const int block = 30 + 10 + 12; // Local header, member.bin, XZ stream header.
        archive[block + 2] = 0x7f;
        BitConverter.GetBytes(OfficeCrc32.Compute(archive, block, 8)).CopyTo(archive, block + 8);
        using var source = new MemoryStream(archive, writable: false);
        using var inspection = ArchiveReader.Open(source);
        Assert.Collection(inspection.Verify().Members,
            unsupported => {
                Assert.Equal("member.bin", unsupported.Entry.RawName);
                Assert.Equal(ArchiveVerificationStatus.Unsupported, unsupported.Status);
                Assert.Equal("XZ_PROFILE", unsupported.Code);
            },
            stored => {
                Assert.Equal("following.bin", stored.Entry.RawName);
                Assert.Equal(ArchiveVerificationStatus.Verified, stored.Status);
                Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, stored.IntegrityChecks);
            });
    }

    [Fact]
    public void XzVerificationHonorsTheDecoderWindowLimit() {
        using var source = new MemoryStream(Fixture("native-seek.zip"), writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { MaxWindowBytes = 1 });
        var error = Assert.Throws<OfficeLimitExceededException>(() => inspection.Verify());
        Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), error.LimitName);
    }

    [Fact]
    public void NativeEmptyZipMemberUsesStore() {
        using var source = new MemoryStream(Fixture("native-empty-store.zip"), writable: false);
        using var inspection = ArchiveReader.Open(source);
        Assert.Equal(ArchiveCompression.Stored, Assert.Single(inspection.Entries).Compression);
        Assert.Equal(Fixture("empty.bin"), Assert.Single(ArchiveFormatReader.ReadZip(Fixture("native-empty-store.zip"))).Data);
    }

    private static byte[] Write(bool descriptors, byte[] plain, int chunkSize) {
        using var output = new ZipArchiveWriterTests.NonSeekableWriteStream();
        using var writer = new ZipArchiveWriter(output,
            new ZipArchiveWriterOptions { Compression = ArchiveCompression.Xz, DataDescriptors = descriptors }, leaveOpen: true);
        using (Stream entry = writer.CreateEntry("żółć.txt")) {
            for (int position = 0; position < plain.Length; position += chunkSize)
                entry.Write(plain, position, Math.Min(chunkSize, plain.Length - position));
        }
        writer.AddFile("known-empty.bin", Array.Empty<byte>());
        using (writer.CreateEntry("streamed-empty.bin")) { }
        writer.Complete();
        return output.ToArray();
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZipXz", name));
}
