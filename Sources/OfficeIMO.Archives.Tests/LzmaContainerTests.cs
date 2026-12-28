namespace OfficeIMO.Archives.Tests;

public sealed class LzmaContainerTests {
    [Theory]
    [InlineData("7zip-eos.zip")]
    [InlineData("7zip-no-eos.zip")]
    [InlineData("7zip-wide-properties.zip")]
    [InlineData("hand-unknown-version.zip")]
    [InlineData("hand-descriptor.zip")]
    [InlineData("hand-full-zip64.zip")]
    [InlineData("python-eos.zip")]
    [InlineData("python-forced-local-zip64.zip")]
    [InlineData("python-empty.zip", true)]
    [InlineData("hand-empty-no-eos.zip", true)]
    [InlineData("Descriptors/lzma-eos-classic-unsigned.zip")]
    [InlineData("Descriptors/lzma-eos-entry-signed.zip")]
    [InlineData("Descriptors/lzma-eos-full-signed.zip")]
    [InlineData("Descriptors/lzma-eos-full-unsigned.zip")]
    [InlineData("Descriptors/lzma-eos-offset64-classic-signed.zip")]
    [InlineData("Descriptors/lzma-eos-offset64-classic-unsigned.zip")]
    [InlineData("Descriptors/lzma-eos-offset64-wide-signed.zip")]
    [InlineData("Descriptors/lzma-eos-offset64-wide-unsigned.zip")]
    [InlineData("Descriptors/lzma-no-eos-classic-unsigned.zip")]
    [InlineData("Descriptors/lzma-no-eos-entry-signed.zip")]
    [InlineData("Descriptors/lzma-no-eos-full-signed.zip")]
    [InlineData("Descriptors/lzma-no-eos-full-unsigned.zip")]
    [InlineData("Descriptors/lzma-no-eos-offset64-classic-signed.zip")]
    [InlineData("Descriptors/lzma-no-eos-offset64-classic-unsigned.zip")]
    [InlineData("Descriptors/lzma-no-eos-offset64-wide-signed.zip")]
    [InlineData("Descriptors/lzma-no-eos-offset64-wide-unsigned.zip")]
    public void ReadsCompleteZipLzmaProfiles(string name, bool empty = false) {
        var member = Assert.Single(ArchiveFormatReader.ReadZip(Fixture(name)));
        Assert.Equal(Expected(empty), member.Data);
    }

    /// <summary>bsdtar 3.8.9 stores an empty file as an LZMA end marker without the properties that belong in front of it.</summary>
    [Fact]
    public void ReadsTheEmptyLzmaMembersOfBsdtar() {
        byte[] zip = Convert.FromBase64String("UEsDBD8ACgAOANAAnF0AAAAAAAAAAAAAAAAJACAAZW1wdHkudHh0dXgLAAEEAAAAAAQAAAAAVVQNAAf4mTFr+Jkxa/iZMWsAg//7///AAAAAUEsHCAAAAAAKAAAAAAAAAFBLAwQ/AAoADgDQAJxdAAAAAAAAAAAAAAAABQAgAGEudHh0dXgLAAEEAAAAAAQAAAAAVVQNAAf4mTFr+Jkxa/iZMWsFCAUAXQAAgAAAMZvKGdrpytI7mbYD//7VoABQSwcI79gjnRsAAAAIAAAAUEsBAj8DPwAKAA4A0ACcXQAAAAAKAAAAAAAAAAkAGAAAAAAAAAAAALaBAAAAAGVtcHR5LnR4dHV4CwABBAAAAAAEAAAAAFVUBQAB+Jkxa1BLAQI/Az8ACgAOANAAnF3v2COdGwAAAAgAAAAFABgAAAAAAAAAAAC2gWEAAABhLnR4dHV4CwABBAAAAAAEAAAAAFVUBQAB+Jkxa1BLBQYAAAAAAgACAJoAAADPAAAAAAA=");
        using var inspection = ArchiveReader.Open(new MemoryStream(zip));
        Assert.All(inspection.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        Assert.Equal(new[] { "", "content\n" }, inspection.ReadFiles().Select(file => Encoding.ASCII.GetString(file.Bytes.ToArray())));

        // Any other byte in the empty member's end marker is damage, and so is a marker that both headers deny.
        for (int index = 0; index < 10; index++) AssertDamaged(copy => copy[71 + index] ^= 1);
        AssertDamaged(copy => {
            copy[6] &= 0xfd;
            copy[ArchiveZipInspectionTests.Central(copy) + 8] &= 0xfd;
        });

        void AssertDamaged(Action<byte[]> damage) {
            byte[] copy = (byte[])zip.Clone();
            damage(copy);
            using var damaged = ArchiveReader.Open(new MemoryStream(copy));
            Assert.Equal(new[] { ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Verified },
                damaged.Verify().Members.Select(member => member.Status));
        }
    }

    [Theory]
    [InlineData("7zip-eos.zip", "sample.bin")]
    [InlineData("Descriptors/lzma-no-eos-full-unsigned.zip", "data.bin")]
    public void ZipLzmaIsInventoriedVerifiedAndExtractedWithItsCrc(string name, string memberName) {
        byte[] zip = Fixture(name);
        using var inspection = ArchiveReader.Open(new MemoryStream(zip));
        var member = Assert.Single(inspection.Entries);
        Assert.True(member.CanRead);
        Assert.Equal(memberName, member.RawName);
        Assert.Equal(ArchiveCompression.Lzma, member.Compression);
        Assert.Equal((ushort)14, member.RawCompression);
        var verified = Assert.Single(inspection.Verify().Members);
        Assert.Same(member, verified.Entry);
        Assert.Equal(ArchiveVerificationStatus.Verified, verified.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, verified.IntegrityChecks);

        using var batch = inspection.ReadMembers(new[] { member.Ordinal }, member.Length);
        using var copied = new MemoryStream();
        Assert.Single(batch.Members).Content.CopyTo(copied);
        Assert.Equal(Expected(), copied.ToArray());
        using var fixture = new ArchiveFixtures();
        var extracted = ArchiveReader.Extract(fixture.Package(zip), fixture.Destination);
        Assert.Equal(ArchiveFormat.Zip, extracted.Format);
        var file = Assert.Single(extracted.Files);
        Assert.Equal(memberName, file.RelativePath);
        Assert.Equal(Expected(), File.ReadAllBytes(Path.Combine(fixture.Destination, file.RelativePath)));
    }

    [Theory]
    [InlineData("Descriptors/lzma-eos-full-bad-descriptor-crc.zip")]
    [InlineData("Descriptors/lzma-no-eos-full-bad-descriptor-crc.zip")]
    [InlineData("Descriptors/lzma-eos-bad-classic-wide.zip")]
    [InlineData("Descriptors/lzma-eos-bad-zip64-classic.zip")]
    public void ZipLzmaRejectsInconsistentDescriptorFieldsOrWidth(string name) =>
        AssertInvalidZip(name);

    [Theory]
    [InlineData("bad-flag-eos-present.zip")]
    [InlineData("bad-flag-eos-absent.zip")]
    public void ZipLzmaEndMarkerMustMatchTheFlag(string name) =>
        AssertInvalidZip(name);

    [Theory]
    [InlineData("bad-eos-one-byte-short.zip")]
    [InlineData("bad-eos-trailing.zip")]
    [InlineData("bad-no-eos-nonzero-final.zip")]
    [InlineData("bad-no-eos-one-byte-short.zip")]
    [InlineData("bad-no-eos-trailing.zip")]
    [InlineData("bad-incomplete-envelope.zip")]
    [InlineData("bad-short-properties.zip")]
    [InlineData("bad-extra-properties.zip")]
    [InlineData("bad-outside-properties.zip")]
    [InlineData("bad-properties-byte.zip")]
    [InlineData("bad-range-code-initializer.zip")]
    [InlineData("bad-range-initializer.zip")]
    [InlineData("bad-zip-size-large.zip")]
    [InlineData("bad-zip-size-small.zip")]
    public void ZipVerificationRejectsIncompleteOrMismatchedLzmaFraming(string name) =>
        AssertInvalidZip(name);

    [Fact]
    public void ZipLzmaCrcFailureDoesNotPublishToAStreamOrDisk() {
        byte[] zip = Fixture("bad-zip-crc.zip");
        using var inspection = ArchiveReader.Open(new MemoryStream(zip));
        Assert.True(Assert.Single(inspection.Entries).CanRead);
        Assert.Equal(ArchiveVerificationStatus.Invalid, Assert.Single(inspection.Verify().Members).Status);
        using var destination = Prefilled();
        Assert.Throws<OfficeInvalidFileException>(() => inspection.CopyTo(0, destination));
        AssertUnchanged(destination);

        using var fixture = new ArchiveFixtures();
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(fixture.Package(zip), fixture.Destination));
        Assert.False(Directory.Exists(fixture.Destination));
    }

    [Theory]
    [InlineData(0x04)]
    [InlineData(0x05)]
    public void ZipLzmaRejectsReservedFlags(byte flag) {
        byte[] zip = Fixture("7zip-eos.zip");
        int central = BitConverter.ToInt32(zip, zip.Length - 6);
        zip[6] |= flag;
        zip[central + 8] |= flag;
        using var inspection = ArchiveReader.Open(new MemoryStream(zip));
        var member = Assert.Single(inspection.Entries);
        Assert.False(member.CanRead);
        Assert.Equal("ZIP_FLAGS", member.Diagnostic?.Code);
        Assert.Equal(ArchiveVerificationStatus.Unsupported, Assert.Single(inspection.Verify().Members).Status);
    }

    [Theory]
    [InlineData(0, ArchiveVerificationStatus.Verified)]
    [InlineData(1, ArchiveVerificationStatus.Invalid)]
    public void ZipLzmaDescriptorEndsAtTheFollowingLocalHeader(int gap, ArchiveVerificationStatus firstStatus) {
        byte[] first = Fixture("hand-descriptor.zip"), second = Fixture("python-empty.zip");
        int firstCentral = CentralOffset(first), secondCentral = CentralOffset(second);
        int secondLocalStart = firstCentral + gap;
        using var joined = new MemoryStream();
        joined.Write(first, 0, firstCentral);
        joined.Write(new byte[gap], 0, gap);
        joined.Write(second, 0, secondCentral);
        int centralStart = (int)joined.Position;
        BitConverter.GetBytes(secondLocalStart).CopyTo(second, secondCentral + 42);
        joined.Write(second, secondCentral, second.Length - secondCentral - 22); // Central order varies independently of physical order.
        joined.Write(first, firstCentral, first.Length - firstCentral - 22);
        byte[] eocd = first.Skip(first.Length - 22).ToArray();
        BitConverter.GetBytes((ushort)2).CopyTo(eocd, 8);
        BitConverter.GetBytes((ushort)2).CopyTo(eocd, 10);
        BitConverter.GetBytes((int)joined.Position - centralStart).CopyTo(eocd, 12);
        BitConverter.GetBytes(centralStart).CopyTo(eocd, 16);
        joined.Write(eocd, 0, eocd.Length);

        using var inspection = ArchiveReader.Open(joined);
        Assert.Collection(inspection.Verify().Members,
            empty => {
                Assert.Equal(0L, empty.Entry.Length);
                Assert.Equal(ArchiveVerificationStatus.Verified, empty.Status);
            },
            descriptor => {
                Assert.Equal(6126L, descriptor.Entry.Length);
                Assert.Equal(firstStatus, descriptor.Status);
            });
    }

    [Theory]
    [InlineData("xz-unknown.lzma")]
    [InlineData("python-unknown.lzma")]
    [InlineData("hand-known-eos.lzma")]
    [InlineData("hand-known-no-eos.lzma")]
    [InlineData("hand-dict-zero.lzma")]
    [InlineData("hand-dict-noncanonical.lzma")]
    [InlineData("hand-wide-properties.lzma")]
    [InlineData("python-empty.lzma", true)]
    [InlineData("hand-empty-known-eos.lzma", true)]
    [InlineData("hand-empty-known-no-eos.lzma", true)]
    public void ExplicitLzmaAloneReadsKnownUnknownAndEmptyMembers(string name, bool empty = false) {
        byte[] expected = Expected(empty);
        using var source = new MemoryStream(Fixture(name));
        using var destination = new MemoryStream();
        Assert.Equal(expected.LongLength, LzmaAloneArchive.Decompress(source, destination));
        Assert.Equal(expected, destination.ToArray());
        Assert.Equal(source.Length, source.Position);
        Assert.True(destination.CanWrite);
    }

    [Theory]
    [InlineData("bad-alone-short-header.lzma")]
    [InlineData("bad-alone-short-initializer.lzma")]
    [InlineData("bad-alone-range-code-initializer.lzma")]
    [InlineData("bad-alone-range-initializer.lzma")]
    [InlineData("bad-alone-properties-byte.lzma")]
    [InlineData("bad-alone-size-small.lzma")]
    [InlineData("bad-alone-size-large.lzma")]
    [InlineData("bad-alone-missing-eos.lzma")]
    [InlineData("bad-alone-unknown-eos-truncated.lzma")]
    [InlineData("bad-alone-known-eos-truncated.lzma")]
    [InlineData("bad-alone-known-no-eos-truncated.lzma")]
    [InlineData("bad-alone-known-nonzero-final.lzma")]
    [InlineData("bad-alone-known-no-eos-trailing.lzma")]
    [InlineData("bad-alone-unknown-trailing.lzma")]
    [InlineData("bad-alone-concatenated.lzma")]
    public void ExplicitLzmaAloneRejectsAnInvalidExtentBeforePublishing(string name) {
        using var source = new MemoryStream(Fixture(name));
        using var destination = Prefilled();
        Assert.Throws<OfficeInvalidFileException>(() => LzmaAloneArchive.Decompress(source, destination));
        AssertUnchanged(destination);
    }

    [Fact]
    public void LzmaAlonePathAndStreamNameSelectASingleFileWithoutAContentSignature() {
        byte[] bytes = Fixture("xz-unknown.lzma");
        using var fixture = new ArchiveFixtures();
        string package = Path.Combine(fixture.Root, "sample.lzma.LZMA");
        File.WriteAllBytes(package, bytes);
        using var inspection = ArchiveReader.Open(package, new() {
            OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxEntryCount = 1 })
        });
        Assert.Equal(ArchiveFormat.LzmaAlone, inspection.Format);
        var member = Assert.Single(inspection.Entries);
        Assert.Equal("sample.lzma", member.RawName);
        Assert.Equal(ArchiveCompression.Lzma, member.Compression);
        var verified = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, verified.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure, verified.IntegrityChecks);

        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(fixture.Package(bytes)));
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(package, fixture.Destination,
            new() { AllowedFormats = new[] { ArchiveFormat.Tar } }));
        Assert.False(Directory.Exists(fixture.Destination));
        var disk = ArchiveReader.Extract(package, fixture.Destination, new() {
            AllowedFormats = new[] { ArchiveFormat.LzmaAlone },
            OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxEntryCount = 1 })
        });
        Assert.Equal(ArchiveFormat.LzmaAlone, disk.Format);
        Assert.Equal(Expected(), File.ReadAllBytes(Path.Combine(fixture.Destination, Assert.Single(disk.Files).RelativePath)));

        string streamedPath = Path.Combine(fixture.Root, "streamed");
        // XZ LZMA-alone output for 1,024 zero bytes, the two end blocks of an empty TAR.
        byte[] packedTar = Convert.FromBase64String("XQAAgAD//////////wAAb/3//6O3gAyC2///n/AAAA==");
        Assert.Empty(ArchiveFormatReader.ListTar(new MemoryStream(new byte[1024])));
        using var source = new MemoryStream(new byte[] { 0xA5 }.Concat(packedTar).ToArray());
        source.Position = 1;
        var streamed = ArchiveReader.Extract(source, streamedPath, new ArchiveExtractionOptions { SourceName = "virtual.tar.LzMa" });
        Assert.Equal(ArchiveFormat.LzmaAlone, streamed.Format);
        Assert.Equal("virtual.tar", Assert.Single(streamed.Files).RelativePath);
        Assert.Equal(new byte[1024], File.ReadAllBytes(Path.Combine(streamedPath, "virtual.tar")));
    }

    [Fact]
    public void LzmaWindowsAndUnsignedLengthsUseDistinctResourceLimits() {
        byte[] zeroDictionary = Fixture("hand-dict-zero.lzma");
        using var output = Prefilled();
        var low = Assert.Throws<OfficeLimitExceededException>(() =>
            LzmaAloneArchive.Decompress(new MemoryStream(zeroDictionary), output, new() { MaxWindowBytes = 4095 }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxWindowBytes), low.LimitName);
        AssertUnchanged(output);
        Assert.Equal(6126L, LzmaAloneArchive.Decompress(new MemoryStream(zeroDictionary), Stream.Null, new() { MaxWindowBytes = 4096 }));

        byte[] oversizedDictionary = Fixture("hand-known-no-eos.lzma");
        oversizedDictionary[1] = 1;
        oversizedDictionary[2] = oversizedDictionary[3] = 0;
        oversizedDictionary[4] = 32; // 512 MiB + 1 byte
        var cap = Assert.Throws<OfficeLimitExceededException>(() =>
            LzmaAloneArchive.Decompress(new MemoryStream(oversizedDictionary), output, new() { MaxWindowBytes = long.MaxValue }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxWindowBytes), cap.LimitName);
        Assert.Equal(512L * 1024 * 1024, cap.Limit);
        AssertUnchanged(output);

        byte[] unsignedLength = Fixture("hand-known-no-eos.lzma");
        unsignedLength[12] = 0x80;
        var size = Assert.Throws<OfficeLimitExceededException>(() =>
            LzmaAloneArchive.Decompress(new MemoryStream(unsignedLength), output, new() {
                MaxExpandedBytes = long.MaxValue
            }));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxExpandedBytes), size.LimitName);
        AssertUnchanged(output);
    }

    [Fact]
    public void UnknownLzmaAloneBoundsProducedBytesAndDecoderWorkBeforePublication() {
        byte[] packed = Fixture("xz-unknown.lzma");
        using var output = Prefilled();
        ArchiveDecompressionOptions limit = new() { MaxExpandedBytes = 6125 };
        var expanded = Assert.Throws<OfficeLimitExceededException>(() =>
            LzmaAloneArchive.Decompress(new MemoryStream(packed), output, limit));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxExpandedBytes), expanded.LimitName);
        limit.MaxExpandedBytes = 6126;
        Assert.Equal(6126L, LzmaAloneArchive.Decompress(new MemoryStream(packed), Stream.Null, limit));
        limit.MaxDecompressionWorkBytes = packed.Length + 1;
        var work = Assert.Throws<OfficeLimitExceededException>(() =>
            LzmaAloneArchive.Decompress(new MemoryStream(packed), output, limit));
        Assert.Equal(nameof(ArchiveDecompressionOptions.MaxDecompressionWorkBytes), work.LimitName);
        AssertUnchanged(output);
    }

    private static void AssertInvalidZip(string name) {
        using var source = new MemoryStream(Fixture(name));
        using var inspection = ArchiveReader.Open(source);
        Assert.True(Assert.Single(inspection.Entries).CanRead);
        var outcome = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, outcome.Status);
        Assert.Equal(ArchiveIntegrityChecks.None, outcome.IntegrityChecks);
    }

    private static byte[] Expected(bool empty = false) => empty ? Array.Empty<byte>() : Fixture("sample.bin");
    private static int CentralOffset(byte[] zip) => BitConverter.ToInt32(zip, zip.Length - 6);
    internal static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentLzmaContainers", name));

    private static MemoryStream Prefilled() {
        var output = new MemoryStream();
        output.WriteByte(0x3B);
        return output;
    }

    private static void AssertUnchanged(MemoryStream output) {
        Assert.Equal(new byte[] { 0x3B }, output.ToArray());
        Assert.Equal(1, output.Position);
    }
}
