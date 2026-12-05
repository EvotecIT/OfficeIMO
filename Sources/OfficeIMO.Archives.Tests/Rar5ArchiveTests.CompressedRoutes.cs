using OfficeIMO.Archives.Rar5;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    [Theory]
    [InlineData("known-size-without-data-checksum.rar", ArchiveIntegrityChecks.Structure)]
    [InlineData("known-size-with-crc32.rar", ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum)]
    public void VerifiesKnownSizeCompressedMembersAndReportsOnlyChecksTheyDeclare(string fixture, ArchiveIntegrityChecks checks) {
        using var input = new MemoryStream(Fixture(fixture), writable: false);
        using var archive = ArchiveInspector.Open(input);
        Assert.True(Assert.Single(archive.Entries).CanRead);
        var verified = Assert.Single(archive.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, verified.Status);
        Assert.Equal(checks, verified.IntegrityChecks);
        using var output = archive.OpenRead(0);
        Assert.Equal(41, output.Length);
        Assert.Equal("97b99bb12b821e989ccfa86a0151dfc02b21fbff0235bb3838ab7f89f3aa0303", Sha256(output));
    }

    [Fact]
    public void CompressedRar5DocumentsReachTheReaderHandlerWithOnePayloadCharge() {
        byte[] data = Fixture("known-size-with-crc32.rar");
        byte[] originalName = Encoding.ASCII.GetBytes("payload.bin");
        ReplaceNameAndRefreshHeader(data, Find(data, originalName), originalName, "payload.txt");
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = 41 });
        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(readerArchiveOptions: new ReaderArchiveOptions { OperationBudget = budget }).Build();
        using var input = new MemoryStream(data, writable: false);
        var chunks = reader.Enumerate(input, "documents.rar", new ReaderOptions { ComputeHashes = false }).ToArray();
        ReaderChunk document = Assert.Single(chunks);
        Assert.Equal("documents.rar::payload.txt", document.Location.Path);
        Assert.Equal("RAR5 " + new string('q', 35), document.Text.TrimEnd('\r', '\n'));
        Assert.Equal(data.Length, budget.Usage.InputBytes);
        Assert.Equal(41, budget.Usage.SelectedBytes);
        Assert.Equal(41, budget.Usage.ExpandedBytes);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SolidRar5DocumentsShareOneDecodedPrefixInReader(bool corruptTail) {
        byte[] data = Fixture("solid-tables-and-state.rar");
        if (corruptTail) CorruptSolidTailChecksum(data);
        foreach (string name in new[] { "a", "z" }) {
            byte[] originalName = Encoding.ASCII.GetBytes(name + ".bin");
            ReplaceNameAndRefreshHeader(data, Find(data, originalName), originalName, name + ".txt");
        }
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 11, MaxSelectedBytes = 11 });
        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
            .AddArchiveHandler(readerArchiveOptions: new ReaderArchiveOptions { OperationBudget = budget }).Build();
        using var input = new MemoryStream(data, writable: false);
        var chunks = reader.Enumerate(input, "documents.rar", new ReaderOptions { ComputeHashes = false }).ToArray();
        Assert.Collection(chunks, first => Assert.Equal("abcdefde", first.Text.TrimEnd('\r', '\n')),
            last => {
                if (corruptTail) {
                    Assert.Equal("documents.rar::z.txt", last.Location.Path);
                    Assert.Contains("ArchiveCorruptionException", last.Text, StringComparison.Ordinal);
                } else {
                    Assert.Equal("fdZ", last.Text.TrimEnd('\r', '\n'));
                }
            });
        Assert.Equal(11, budget.Usage.SelectedBytes);
        Assert.Equal(11, budget.Usage.ExpandedBytes);
    }

    [Fact]
    public void CancellationDuringThePackedReadStopsTheDecoderBeforeItWritesMemberBytes() {
        using var cancellation = new CancellationTokenSource();
        using var source = new CancelOnNextReadStream(Fixture("producer-m3.rar"), cancellation);
        var options = new ArchiveReadOptions();
        var archive = Rar5Archive.Open(source, options.Limits(), cancellation.Token);
        Rar5Archive.ReadSelection plan = archive.PlanSelection(new[] { 0 }, cancellation.Token);
        archive.AdmitSelection(plan, cancellation.Token);
        source.CancelAfterNextRead = true;
        using var output = new MemoryStream();
        Assert.ThrowsAny<OperationCanceledException>(() => archive.CopySelectedPayloads(plan,
            (_, copy) => copy(output), cancellation.Token));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void PlansAndReadsFilteredProducerContentWithCumulativeChargesAndDetachedStreams() {
        byte[] data = Fixture("producer-delta-blake2sp.rar");
        using var input = new MemoryStream(data, writable: false);
        input.Position = 7;
        using var archive = ArchiveInspector.Open(input);
        var entry = Assert.Single(archive.Entries);
        Assert.Equal(7, input.Position);
        Assert.True(entry.CanRead);
        Assert.Equal(ArchiveCompression.Rar5, entry.Compression);
        Assert.Equal(24576, entry.Length);

        long baselineWork = archive.DecompressionWorkBytes;
        ArchiveReadPlan plan = archive.PlanRead(new[] { entry.Ordinal });
        Assert.Equal(entry.Length, plan.SelectedBytes);
        Assert.Equal(entry.Length, plan.DecodedBytes);
        Assert.Equal(entry.CompressedLength, plan.CompressedPayloadBytes);
        Assert.Equal(baselineWork, archive.DecompressionWorkBytes);
        Assert.Equal(0, archive.ResourceUsage.ExpandedBytes);

        using var output = new MemoryStream();
        archive.CopyTo(entry.Ordinal, output);
        output.Position = 0;
        Assert.Equal(FilteredProducerHash, Sha256(output));

        var member = Assert.Single(archive.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, member.IntegrityChecks);

        long beforeBatch = archive.DecompressionWorkBytes;
        using ArchiveReadBatch batch = archive.ReadMembers(new[] { entry.Ordinal }, entry.Length);
        Assert.Equal(entry.Length, batch.DecodedBytes);
        Assert.True(batch.DecompressionWorkBytes > plan.DecompressionWorkBytes);
        Assert.Equal(archive.DecompressionWorkBytes - beforeBatch, batch.DecompressionWorkBytes);
        Assert.Equal(2 * batch.DecompressionWorkBytes, beforeBatch - baselineWork);
        Assert.Equal(3 * entry.Length, archive.ResourceUsage.SelectedBytes);
        Assert.Equal(3 * entry.Length, archive.ResourceUsage.ExpandedBytes);
        Assert.Equal(data.Length, archive.ResourceUsage.InputBytes);
        Assert.Equal(7, input.Position);

        archive.Dispose();
        Stream plaintext = Assert.Single(batch.Members).Content;
        Assert.False(plaintext.CanWrite);
        Assert.Equal(FilteredProducerHash, Sha256(plaintext));
    }

    [Fact]
    public void ExtractsFilteredBytesAndDiscardsStagingWhenTheProducerBlake2spFails() {
        byte[] data = Fixture("producer-delta-blake2sp.rar");
        using var good = new ArchiveFixtures();
        ArchiveExtractionResult extraction = ArchiveExtractor.Extract(good.Package(data), good.Destination);
        Assert.Equal(ArchiveFormat.Rar5, extraction.Format);
        ExtractedArchiveFile file = Assert.Single(extraction.Files);
        Assert.Equal(24576, file.Length);
        using (var output = File.OpenRead(Path.Combine(good.Destination, file.RelativePath))) {
            Assert.Equal(FilteredProducerHash, Sha256(output));
        }
        Assert.Equal(file.Length, extraction.ResourceUsage.ExpandedBytes);
        Assert.Equal(file.Length, extraction.ResourceUsage.SelectedBytes);

        // Corrupt the authored BLAKE2sp extra and make the enclosing file header CRC valid again.
        ReplaceAndRefreshHeader(data, 52, new[] { (byte)(data[52] ^ 1) });
        using var bad = new ArchiveFixtures();
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(bad.Package(data), bad.Destination));
        Assert.Contains("BLAKE2sp", error.Message, StringComparison.Ordinal);
        Assert.False(Directory.Exists(bad.Destination));
        Assert.Empty(Directory.GetDirectories(bad.Root, ".officeimo-archive-*"));
    }

    [Fact]
    public void EnforcesWindowSpoolAndDiscoveredWorkLimitsBeforeCallerPublication() {
        byte[] data = Fixture("producer-delta-blake2sp.rar");
        using var input = new MemoryStream(data, writable: false);
        using var output = new MemoryStream();
        using (var windowLimited = ArchiveInspector.Open(input, new ArchiveInspectionOptions { MaxWindowBytes = 131071 })) {
            Assert.Equal(24576, windowLimited.PlanRead(new[] { 0 }).SelectedBytes);
            AssertLimit("MaxWindowBytes", () => windowLimited.CopyTo(0, output));
            Assert.Equal(0, windowLimited.ResourceUsage.SelectedBytes);
            Assert.Equal(0, windowLimited.ResourceUsage.ExpandedBytes);
        }
        long minimumWork;
        using (var spoolLimited = ArchiveInspector.Open(input, new ArchiveInspectionOptions { MaxTemporaryBytes = 24575 })) {
            AssertLimit("MaxTemporaryBytes", () => spoolLimited.CopyTo(0, output));
            Assert.Equal(0, spoolLimited.ResourceUsage.SelectedBytes);
            minimumWork = spoolLimited.DecompressionWorkBytes + spoolLimited.PlanRead(new[] { 0 }).DecompressionWorkBytes;
        }
        using var workLimited = ArchiveInspector.Open(input, new ArchiveInspectionOptions { MaxDecompressionWorkBytes = minimumWork });
        AssertLimit("MaxDecompressionWorkBytes", () => workLimited.CopyTo(0, output));
        Assert.Equal(24576, workLimited.ResourceUsage.ExpandedBytes);
        Assert.Equal(24576, workLimited.ResourceUsage.SelectedBytes);
        Assert.Equal(0, output.Length);

        static void AssertLimit(string name, Action attempt) {
            Assert.Equal(name, Assert.Throws<OfficeInspectionResourceLimitException>(attempt).LimitName);
        }
    }

    private sealed class CancelOnNextReadStream(byte[] bytes, CancellationTokenSource cancellation)
        : MemoryStream(bytes, writable: false) {
        internal bool CancelAfterNextRead { get; set; }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if (CancelAfterNextRead && read != 0) cancellation.Cancel();
            return read;
        }
    }
}
