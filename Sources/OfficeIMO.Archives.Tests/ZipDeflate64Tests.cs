using System.Security.Cryptography;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Archives.Tests;

public sealed class ZipDeflate64Tests {
    private const string NativeZip = "native-level-5.zip";
    private const string NativePayload = "payload.bin";
    private const string NativeHash = "2e78f4b81c9a3c43934c1236360595aa74f07079176061636c6896763b11b047";
    private const string CollisionHash = "73d6ab34c8e9987cc58fbc8589041d4cf921d3d03110283a3df79a3253aab78e";

    [Fact]
    public void NativeMethod9SupportsInventoryPlanningAndAllVerifiedReadRoutes() {
        byte[] zip = Fixture(NativeZip);
        using var inspection = ArchiveInspector.Open(new MemoryStream(zip));
        var entry = Assert.Single(inspection.Entries);
        Assert.True(entry.CanRead);
        Assert.Equal(NativePayload, entry.RawName);
        Assert.Equal(ArchiveCompression.Deflate64, entry.Compression);
        Assert.Equal((ushort)9, entry.RawCompression);
        Assert.Equal(NativePayload, Assert.Single(inspection.Traverse().Entries).Path);
        var plan = inspection.PlanRead(new[] { entry.Ordinal });
        Assert.Same(entry, Assert.Single(plan.Entries));
        Assert.Equal(49334L, plan.CompressedPayloadBytes);
        Assert.Equal(57344L, plan.DecodedBytes);
        Assert.Equal(57344L, plan.SelectedBytes);
        Assert.Equal(49334L + 2 * 57344L, plan.DecompressionWorkBytes);

        using var member = inspection.OpenRead(entry.Ordinal);
        Assert.Equal(NativeHash, Hash(member));
        using var batch = inspection.ReadMembers(new[] { entry.Ordinal }, 57344);
        Assert.Equal(plan.DecompressionWorkBytes, batch.DecompressionWorkBytes);
        Assert.Equal(NativeHash, Hash(Assert.Single(batch.Members).Content));
        using var copy = new MemoryStream();
        inspection.CopyTo(entry.Ordinal, copy);
        Assert.True(copy.CanWrite);
        copy.Position = 0;
        Assert.Equal(NativeHash, Hash(copy));
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify().Members).Status);
        Assert.Equal(NativeHash, Hash(Assert.Single(ArchiveFormatReader.ReadZip(zip)).Data));

        using var fixture = new ArchiveFixtures();
        var extracted = Assert.Single(ArchiveExtractor.Extract(fixture.Package(zip), fixture.Destination).Files);
        Assert.Equal(NativePayload, extracted.RelativePath);
        Assert.Equal(NativeHash, Hash(File.ReadAllBytes(Path.Combine(fixture.Destination, extracted.RelativePath))));
    }

    [Fact]
    public void Deflate64ChecksTheEffectiveHistoryAtThe65536ByteBoundary() {
        byte[] far = Fixture("distance-65536.zip");
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveFormatReader.ReadZip(far, new() { MaxWindowBytes = 65535 }));
        Assert.Equal(nameof(ArchiveReadOptions.MaxWindowBytes), error.LimitName);
        var member = Assert.Single(ArchiveFormatReader.ReadZip(far, new() { MaxWindowBytes = 65536 }));
        Assert.Equal(65539L, member.Length);
        Assert.Equal("23ca3ae2697864c9c10530d7d4aa3810d56a09ab2fd70e78086d3509c40eac6d", Hash(member.Data));

        byte[] small = Fixture("method9-hints-0.zip");
        Assert.Equal("ZZZZ", Encoding.ASCII.GetString(Assert.Single(ArchiveFormatReader.ReadZip(small, new() { MaxWindowBytes = 4 })).Data));
        Assert.Equal(nameof(ArchiveReadOptions.MaxWindowBytes), Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveFormatReader.ReadZip(small, new() { MaxWindowBytes = 3 })).LimitName);
    }

    [Fact]
    public void Deflate64AcceptsTheExtendedMatchLength() {
        var member = Assert.Single(ArchiveFormatReader.ReadZip(Fixture("length-65538.zip")));
        Assert.Equal(65539L, member.Length);
        Assert.Equal("82abcd7b965a2c75bef1461e9f5206f47621c1bdeda0aa75de8714ba73dabccc", Hash(member.Data));
    }

    [Theory]
    [InlineData("method9-hints-0.zip", "ZZZZ")]
    [InlineData("method9-hints-2.zip", "ZZZZ")]
    [InlineData("method9-hints-4.zip", "ZZZZ")]
    [InlineData("method9-hints-6.zip", "ZZZZ")]
    [InlineData("method8-hints-6.zip", "A")]
    [InlineData("nonzero-final-padding.zip", "A")]
    [InlineData("empty-encoded.zip", "")]
    [InlineData("empty-encoded-descriptor.zip", "")]
    public void ZipReadsLevelHintsAndCompleteFinalBlocks(string name, string expected) {
        var member = Assert.Single(ArchiveFormatReader.ReadZip(Fixture(name)));
        Assert.Equal(Encoding.ASCII.GetBytes(expected), member.Data);
    }

    [Theory]
    [InlineData("descriptor-classic-signed.zip")]
    [InlineData("descriptor-classic-unsigned.zip")]
    [InlineData("descriptor-zip64-members-signed.zip")]
    [InlineData("descriptor-zip64-members-unsigned.zip")]
    [InlineData("descriptor-local-zip64-only.zip")]
    [InlineData("descriptor-global-zip64.zip")]
    [InlineData("descriptor-utf8-hints.zip")]
    public void Method9ReadsDescriptorsAtTheDeclaredWidth(string name) {
        var member = Assert.Single(ArchiveFormatReader.ReadZip(Fixture(name)));
        Assert.Equal(name == "descriptor-utf8-hints.zip" ? "żółć.bin" : NativePayload, member.RelativePath);
        Assert.Equal("ZZZZ", Encoding.ASCII.GetString(member.Data));
    }

    [Theory]
    [InlineData("descriptor-sig-crc-signed.zip")]
    [InlineData("descriptor-sig-crc-unsigned.zip")]
    public void DescriptorCanUseTheSignatureValueAsTheMembersCrc(string name) {
        var member = Assert.Single(ArchiveFormatReader.ReadZip(Fixture(name)));
        Assert.Equal(92164L, member.Length);
        Assert.Equal(CollisionHash, Hash(member.Data));
    }

    [Theory]
    [InlineData(false, 8)]
    [InlineData(true, 8)]
    [InlineData(true, 1)]
    public void Deflate64DescriptorMustEndAtItsPhysicalMemberBoundary(bool anotherMember, int gap) {
        byte[] zip = Fixture("empty-encoded-descriptor.zip");
        // An eight-byte zero suffix changes the signed descriptor to the wide layout without changing
        // the classic prefix's CRC, compressed size or decoded size. One byte is ordinary padding.
        zip = WithDescriptorGap(zip, gap);
        if (anotherMember) zip = WithFollowingLocalMember(zip);
        Assert.Throws<InvalidDataException>(() => ArchiveFormatReader.ReadZip(zip));
    }

    [Fact]
    public void Deflate64DescriptorCanEndAtTheNextLocalHeaderInReverseCentralOrder() {
        byte[] zip = WithFollowingLocalMember(Fixture("empty-encoded-descriptor.zip"));
        using var inspection = ArchiveInspector.Open(new MemoryStream(zip));
        Assert.Equal(new[] { "żółć.bin", NativePayload }, inspection.Entries.Select(entry => entry.RawName));
        using var first = inspection.OpenRead(1);
        Assert.Equal(-1, first.ReadByte());
        var files = ArchiveFormatReader.ReadZip(zip);
        Assert.Empty(files.Single(f => f.RelativePath == NativePayload).Data);
        Assert.Equal("ZZZZ", Encoding.ASCII.GetString(files.Single(f => f.RelativePath == "żółć.bin").Data));
    }

    [Fact]
    public void OrdinaryDeflateStillAcceptsAGapAfterAValidDescriptor() {
        byte[] zip = WithDescriptorGap(Fixture("empty-encoded-descriptor.zip"), 1);
        // The independent empty payload uses the common Deflate and Deflate64 coding subset.
        zip[8] = zip[CentralOffset(zip) + 10] = 8;
        Assert.Empty(Assert.Single(ArchiveFormatReader.ReadZip(zip)).Data);
    }

    [Theory]
    [InlineData("bad-crc.zip")]
    [InlineData("bad-raw-short-matching-prefix-crc.zip")]
    [InlineData("bad-raw-size-large.zip")]
    [InlineData("empty-no-packed-stream.zip")]
    [InlineData("empty-with-literal-packed.zip")]
    [InlineData("trailing-junk-descriptor.zip")]
    [InlineData("trailing-second-stream.zip")]
    [InlineData("trailing-zero.zip")]
    [InlineData("truncated-last-packed-byte.zip")]
    public void Deflate64CopyRejectsIntegrityFailuresBeforeTouchingTheDestination(string name) {
        using var inspection = ArchiveInspector.Open(new MemoryStream(Fixture(name)));
        Assert.True(Assert.Single(inspection.Entries).CanRead);
        using var destination = new MemoryStream();
        destination.WriteByte(0xa5);

        Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(0, destination));
        Assert.Equal(1L, destination.Position);
        Assert.Equal(new byte[] { 0xa5 }, destination.ToArray());
    }

    [Fact]
    public void Deflate64ExtractionLeavesNoPublishedDirectoryOnPackedExtentFailure() {
        using var fixture = new ArchiveFixtures();
        byte[] zip = Fixture("trailing-junk-descriptor.zip");
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(fixture.Package(zip), fixture.Destination));
        Assert.False(Directory.Exists(fixture.Destination));
        Assert.Empty(Directory.GetDirectories(fixture.Root, ".officeimo-archive-*"));
    }

    [Theory]
    [InlineData("bad-local-crc.zip")]
    [InlineData("bad-local-flags.zip")]
    [InlineData("bad-local-method.zip")]
    [InlineData("bad-local-name.zip")]
    [InlineData("bad-local-packed-size.zip")]
    [InlineData("bad-local-expanded-size.zip")]
    [InlineData("bad-descriptor-crc.zip")]
    [InlineData("bad-descriptor-packed.zip")]
    [InlineData("bad-descriptor-raw.zip")]
    [InlineData("bad-descriptor-missing.zip")]
    [InlineData("bad-descriptor-truncated.zip")]
    [InlineData("bad-descriptor-zip64-narrow.zip")]
    [InlineData("classic-fields-wide-descriptor.zip")]
    public void Deflate64RejectsInconsistentLocalRecordsBeforeEntrySelection(string name) {
        int selections = 0;
        Assert.Throws<InvalidDataException>(() => ArchiveFormatReader.ReadZip(Fixture(name), new() {
            IncludeFile = _ => { selections++; return false; }
        }));
        Assert.Equal(0, selections);
    }

    [Theory]
    [InlineData("reserved-bit4.zip")]
    [InlineData("patched-data-bit5.zip")]
    [InlineData("reserved-bit15.zip")]
    public void UnsupportedDeflate64FlagsStayVisibleAndUnusable(string name) {
        byte[] zip = Fixture(name);
        using var inspection = ArchiveInspector.Open(new MemoryStream(zip));
        var entry = Assert.Single(inspection.Entries);
        Assert.False(entry.CanRead);
        Assert.Equal("ZIP_FLAGS", entry.Diagnostic?.Code);
        Assert.Throws<NotSupportedException>(() => inspection.PlanRead(new[] { entry.Ordinal }));
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ReadZip(zip));
    }

    [Fact]
    public void ZipDeflate64DoesNotWidenEncryptionPackageOrEditorPolicies() {
        byte[] zip = Fixture("method9-hints-0.zip");
        using var input = new MemoryStream(zip);
        using var package = OfficeZipPackageReader.Open(input);
        Assert.True(package.Contains(NativePayload));
        Assert.Throws<InvalidDataException>(() => package.OpenMember(NativePayload));

        using var fixture = new ArchiveFixtures();
        string path = fixture.Package(zip);
        Assert.Throws<NotSupportedException>(() => ZipArchiveEditor.Update(path, edit => edit.Rename(0, "renamed.bin")));
        Assert.Equal(zip, File.ReadAllBytes(path));

        // Add the traditional encryption flag consistently while leaving method 9.
        // An unsupported codec must be rejected before attempting password or ciphertext processing.
        int centralOffset = (int)BitConverter.ToUInt32(zip, zip.Length - 6);
        zip[6] |= 1;
        zip[centralOffset + 8] |= 1;
        using var encrypted = ArchiveInspector.Open(new MemoryStream(zip), new() { Password = "unused" });
        Assert.Equal("ZIP_COMPRESSION", Assert.Single(encrypted.Entries).Diagnostic?.Code);
        Assert.Throws<NotSupportedException>(() => encrypted.OpenRead(0));
    }

    private static byte[] Fixture(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZipDeflate64", name));

    private static int CentralOffset(byte[] zip) => (int)BitConverter.ToUInt32(zip, zip.Length - 6);

    private static byte[] WithDescriptorGap(byte[] zip, int gap) {
        int central = CentralOffset(zip);
        byte[] result = zip.Take(central).Concat(new byte[gap]).Concat(zip.Skip(central)).ToArray();
        BitConverter.GetBytes(central + gap).CopyTo(result, result.Length - 6);
        return result;
    }

    private static byte[] WithFollowingLocalMember(byte[] first) {
        byte[] second = Fixture("descriptor-utf8-hints.zip");
        int firstLocalLength = CentralOffset(first), secondLocalLength = CentralOffset(second);
        byte[] firstCentral = first.Skip(firstLocalLength).Take(first.Length - firstLocalLength - 22).ToArray();
        byte[] secondCentral = second.Skip(secondLocalLength).Take(second.Length - secondLocalLength - 22).ToArray();
        BitConverter.GetBytes(firstLocalLength).CopyTo(secondCentral, 42);
        byte[] eocd = first.Skip(first.Length - 22).ToArray();
        BitConverter.GetBytes((ushort)2).CopyTo(eocd, 8);
        BitConverter.GetBytes((ushort)2).CopyTo(eocd, 10);
        BitConverter.GetBytes(firstCentral.Length + secondCentral.Length).CopyTo(eocd, 12);
        BitConverter.GetBytes(firstLocalLength + secondLocalLength).CopyTo(eocd, 16);
        return first.Take(firstLocalLength).Concat(second.Take(secondLocalLength)).Concat(secondCentral)
            .Concat(firstCentral).Concat(eocd).ToArray();
    }

    private static string Hash(byte[] bytes) {
        using var stream = new MemoryStream(bytes, writable: false);
        return Hash(stream);
    }

    private static string Hash(Stream stream) {
        using var checksum = SHA256.Create();
        return BitConverter.ToString(checksum.ComputeHash(stream)).Replace("-", "").ToLowerInvariant();
    }
}
