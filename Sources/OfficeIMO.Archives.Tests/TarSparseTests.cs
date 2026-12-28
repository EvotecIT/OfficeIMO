using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class TarSparseTests {
    [Theory]
    [InlineData("native-0.0-seek.tar")]
    [InlineData("native-0.1-seek.tar")]
    [InlineData("native-1.0-seek.tar")]
    [InlineData("native-1.0-raw-hole-detection.tar")]
    public void NativeSparseMembersRetainLogicalBytesAndTheFollowingHeader(string fixture) {
        string path = Fixture(fixture);
        using var source = File.OpenRead(path);
        IReadOnlyList<TarArchiveEntry> entries = ArchiveFormatReader.ListTar(source);
        Assert.Equal(new[] { "docs/islands.bin", "docs/full.bin", "docs/enddata.bin", "docs/empty.bin", "docs/dense-zero.bin", "tail.txt" },
            entries.Select(member => member.Name));
        Assert.Equal(new long[] { 37007, 21233, 8215, 0, 25, 24 }, entries.Select(member => member.Length));

        var files = ArchiveFormatReader.ReadTar(File.ReadAllBytes(path)).ToDictionary(member => member.RelativePath);
        Assert.Equal("8847c0d859b70b52738e3d83732db68d7a5720a25feb60ad333addc0fcebe85f", Digest(files["docs/islands.bin"].Data));
        Assert.Equal("2e8147088d5b78f06ac70821cae0490b02204c43c46672a35fe8ed4e3930d635", Digest(files["docs/full.bin"].Data));
        Assert.Equal("36e18e285e58addf4d26d434f91ad2c4b94454b12a3f58f58c6844bf5ae00b5d", Digest(files["docs/enddata.bin"].Data));
        Assert.Empty(files["docs/empty.bin"].Data);
        Assert.Equal("61126de1b795b976f3ac878f48e88fa77a87d7308ba57c7642b9e1068403a496", Digest(files["docs/dense-zero.bin"].Data));
        Assert.Equal("1ddfe05f35df81c9b7ab8536cf9cc7fd251fe3480fc62c406c325c23dbc065a2", Digest(files["tail.txt"].Data));
    }

    [Fact]
    public void MultiBlockMapUsesLogicalLimitsAndStreamsExactSelectedOutput() {
        string path = Fixture("native-1.0-multiblock-map.tar");
        const int logical = 909329;
        const string expected = "aa56e7d93aa0f9c770f1875471fef4fb806a93f650d77f841440b45abc657803";
        using var inspection = ArchiveReader.Open(path);
        var plan = inspection.PlanRead(new[] { 1, 0 });
        Assert.Equal(logical + 24, plan.SelectedBytes);
        Assert.Equal(450560 + 1536 + 24, plan.CompressedPayloadBytes);
        using var copy = new MemoryStream();
        inspection.CopyTo(0, copy);
        Assert.Equal(expected, Digest(copy.ToArray()));

        using var output = new ArchiveFixtures();
        ArchiveReader.Extract(path, output.Destination, new() { IncludeFile = name => name == "docs/many.bin", MaxExpandedBytes = logical });
        Assert.Equal(expected, Digest(File.ReadAllBytes(Path.Combine(output.Destination, "docs", "many.bin"))));
        Assert.False(File.Exists(Path.Combine(output.Destination, "tail.txt")));
    }

    [Theory]
    [InlineData("hand-0.0-baseline-unaligned-offset.tar", "docs/probe.bin")]
    [InlineData("hand-0.1-pax-size-physical-override.tar", "docs/probe.bin")]
    [InlineData("hand-1.0-leading-zero-number.tar", "docs/probe.bin")]
    [InlineData("hand-1.0-trailing-hole-no-eof-sentinel.tar", "docs/probe.bin")]
    [InlineData("hand-1.0-utf8-sparse-name.tar", "docs/żółć.bin")]
    [InlineData("hand-0.1-path-conflict.tar", "docs/probe.bin")]
    [InlineData("hand-1.0-path-conflict.tar", "docs/probe.bin")]
    [InlineData("hand-0.1-path-before-sparse-name.tar", "docs/probe.bin")]
    [InlineData("hand-1.0-path-before-sparse-name.tar", "docs/probe.bin")]
    public void LogicalNamesAndContentsMatchTheIndependentSparseControls(string fixture, string name) {
        var entries = ArchiveFormatReader.ReadTar(File.ReadAllBytes(Fixture(fixture)));
        Assert.Equal(new[] { name, "tail.txt" }, entries.Select(entry => entry.RelativePath));
        Assert.Equal("ac3a559cdffe08f2e5988e893515059675b9297ef1d679d0bf792dcfd4196764", Digest(entries[0].Data));
    }

    [Theory]
    [InlineData("hand-dense-local-sparse-deletion.tar")]
    [InlineData("hand-dense-global-sparse-deletion.tar")]
    public void EmptyPaxSparseDeletionKeepsTheMemberDense(string fixture) {
        var entry = Assert.Single(ArchiveFormatReader.ReadTar(File.ReadAllBytes(Fixture(fixture))));
        Assert.Equal("dense.txt", entry.RelativePath);
        Assert.Equal("Dense PAX record\n", Encoding.ASCII.GetString(entry.Data));
    }

    [Theory]
    [InlineData("hand-0.1-empty-extent-fields.tar")]
    [InlineData("hand-0.1-deleted-extent-fields.tar")]
    [InlineData("hand-1.0-deleted-extent-fields.tar")]
    public void InactiveExtentFieldsDoNotCompeteWithTheSparseMap(string fixture) {
        var entries = ArchiveFormatReader.ReadTar(File.ReadAllBytes(Fixture(fixture)));
        Assert.Equal(new[] { "docs/probe.bin", "tail.txt" }, entries.Select(entry => entry.RelativePath));
        Assert.Equal(new byte[] { 0, 0, 0, 0, 65, 66, 67, 0, 0, 0, 0, 0 }, entries[0].Data);
        Assert.Equal("tail", Encoding.ASCII.GetString(entries[1].Data));
    }

    [Fact]
    public void AZeroRegionMapUsesTheDeclaredLogicalLength() {
        var entries = ArchiveFormatReader.ReadTar(File.ReadAllBytes(Fixture("hand-0.1-fully-sparse-empty-map.tar")));
        Assert.Equal("docs/probe.bin", entries[0].RelativePath);
        Assert.Equal("b1fb0079828ab653919011a9f8cfdd3704387eb08e1dc971155b33c03e0da1ef", Digest(entries[0].Data));
        Assert.Equal("tail.txt", entries[1].RelativePath);
    }

    [Fact]
    public void WrappedSparseReadChargesOnlyTheHolesAfterTheTarWasStaged() {
        const long storedTar = 30720, logical = 37007, holes = logical - 12288;
        string path = Fixture("native-1.0-wrapped.tar.gz");
        var budget = new ArchiveOperationBudget(new() { MaxExpandedBytes = storedTar + holes });
        using var inspection = ArchiveReader.Open(path, new() { OperationBudget = budget });
        Assert.Equal(ArchiveFormat.TarGZip, inspection.Format);
        Assert.Equal(storedTar, budget.Usage.ExpandedBytes);
        var plan = inspection.PlanRead(new[] { 0 });
        Assert.Equal(logical, plan.SelectedBytes);
        Assert.Equal(holes, plan.DecodedBytes);
        using var batch = inspection.ReadMembers(new[] { 0 }, logical);
        using var copied = new MemoryStream();
        Assert.Single(batch.Members).Content.CopyTo(copied);
        Assert.Equal("8847c0d859b70b52738e3d83732db68d7a5720a25feb60ad333addc0fcebe85f", Digest(copied.ToArray()));
        Assert.Equal(storedTar + holes, budget.Usage.ExpandedBytes);
        Assert.Throws<OfficeLimitExceededException>(() => inspection.OpenRead(0));
    }

    [Fact]
    public void TheInBodyMapIsChargedToTheMetadataLimit() {
        using var source = File.OpenRead(Fixture("native-1.0-multiblock-map.tar"));
        Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(source, new() { MaxMetadataBytes = 1100 }));
    }

    [Theory]
    [InlineData("hand-1.0-unknown-major-version.tar")]
    [InlineData("hand-1.0-unknown-minor-version.tar")]
    [InlineData("hand-1.2-unknown-single-version.tar")]
    public void UnknownSparseVersionIsUnsupported(string fixture) {
        using var source = File.OpenRead(Fixture(fixture));
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ListTar(source));
    }

    [Theory]
    [InlineData("hand-0.0-count-mismatch.tar")]
    [InlineData("hand-0.0-nonregular-type.tar")]
    [InlineData("hand-0.0-reversed-key-order.tar")]
    [InlineData("hand-0.1-odd-map-fields.tar")]
    [InlineData("hand-0.1-repeated-inconsistent-map.tar")]
    [InlineData("hand-0.1-competing-extent-fields.tar")]
    [InlineData("hand-1.0-competing-extent-fields.tar")]
    [InlineData("hand-1.0-nonzero-map-padding.tar")]
    [InlineData("hand-1.0-overlap.tar")]
    [InlineData("hand-1.0-sum-undershoots-stored-body.tar")]
    [InlineData("hand-1.0-overflow-64-bit-value.tar")]
    public void InvalidSparseMapsAreRejectedBeforeContentIsOffered(string fixture) {
        using var source = File.OpenRead(Fixture(fixture));
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ListTar(source));
    }

    [Fact]
    public void SmallStoredExtentCannotBypassLogicalEntryLimit() {
        using var source = File.OpenRead(Fixture("hand-0.0-logical-size-limit.tar"));
        using (var limited = ArchiveReader.Open(source, new() { MaxEntryBytes = 1024, MaxExpandedBytes = long.MaxValue }))
            Assert.Throws<OfficeLimitExceededException>(() => limited.OpenRead(0));
        source.Position = 0;
        var entries = ArchiveFormatReader.ListTar(source, new() { MaxEntryBytes = 3L * 1024 * 1024 * 1024 });
        Assert.Equal(2147483649L, entries[0].Length);
        Assert.Equal("tail.txt", entries[1].Name);
    }

    private static string Fixture(string name) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTarSparse", name);

    private static string Digest(byte[] bytes) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
    }
}
