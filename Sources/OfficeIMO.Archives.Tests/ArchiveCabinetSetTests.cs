using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveCabinetSetTests {
    private static readonly string FixtureRoot = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentCabinetSets");

    [Theory]
    [InlineData("store", "start.bin spanning.bin tail.bin")]
    [InlineData("mszip", "start.bin spanning.bin tail.bin")]
    [InlineData("lzx", "start.bin spanning.bin tail.bin")]
    [InlineData("tiny", "one.bin")]
    [InlineData("dense", "meta.bin before.bin cross.bin later.bin tail.bin")]
    [InlineData("linked", "a.bin b.bin c.bin")]
    [InlineData("bothfolders", "a.bin b.bin c.bin")]
    [InlineData("aligned", "one.bin")]
    [InlineData("zero_residual", "one.bin")]
    [InlineData("reserve", "one.bin")]
    public void CompleteNativeSetsDecodeTheirLogicalMembersOncePerFolder(string caseName, string names) {
        MemoryStream[] inputs = Volumes(caseName);
        try {
            using var inspection = ArchiveInspector.OpenCabinetVolumes(inputs);
            Assert.Equal(ArchiveFormat.Cab, inspection.Format);
            Assert.Equal(inputs.Length, inspection.VolumeCount);
            Assert.Equal(names.Split(' '), inspection.Entries.Select(entry => entry.RawName));
            Assert.All(inputs, input => Assert.Equal(input.Length, input.Position));
            int[] reverseOrder = Enumerable.Range(0, inspection.Entries.Count).Reverse().ToArray();
            var plan = inspection.PlanRead(reverseOrder);
            Assert.Equal(0, inspection.ReadBytes);
            Assert.Equal(0, inspection.DecompressionWorkBytes);
            using ArchiveReadBatch result = inspection.ReadMembers(reverseOrder, plan.SelectedBytes);
            Assert.Equal(reverseOrder, result.Members.Select(member => member.Entry.Ordinal));
            foreach (ArchiveReadMember member in result.Members)
                Assert.Equal(ExpectedHash(caseName, member.Entry.RawName), Hash(member.Content));
            Assert.Equal(plan.DecodedBytes, result.DecodedBytes);
            Assert.Equal(plan.DecompressionWorkBytes, result.DecompressionWorkBytes);
        } finally { foreach (MemoryStream input in inputs) input.Dispose(); }
    }

    [Theory]
    [InlineData("dense")]
    [InlineData("mszip")]
    [InlineData("lzx")]
    public void StagedMembersRemainVerifiedAndReadableAfterTheSetInspectionIsDisposed(string caseName) {
        MemoryStream[] inputs = Volumes(caseName);
        try {
            using var inspection = ArchiveInspector.OpenCabinetVolumes(inputs);
            int[] ordinals = Enumerable.Range(0, inspection.Entries.Count).Reverse().ToArray();
            var plan = inspection.PlanRead(ordinals);
            using var batch = inspection.ReadMembersToTemporaryStorage(ordinals, plan.SelectedBytes);
            inspection.Dispose();
            Assert.Equal(ordinals, batch.Members.Select(member => member.Entry.Ordinal));
            Assert.Equal(plan.DecodedBytes, batch.DecodedBytes);
            Assert.Equal(plan.DecompressionWorkBytes, batch.DecompressionWorkBytes);
            foreach (ArchiveReadMember member in batch.Members)
                Assert.Equal(ExpectedHash(caseName, member.Entry.RawName), Hash(member.Content));
        } finally { foreach (MemoryStream input in inputs) input.Dispose(); }
    }

    [Theory]
    [InlineData("missing", "CAB_VOLUME_ORDER")]
    [InlineData("reversed", "CAB_VOLUME_ORDER")]
    [InlineData("set identifier", "CAB_VOLUME_ORDER")]
    [InlineData("repeated member", "CAB_CONTINUATION")]
    public void InventoryRejectsIncompleteOrMismatchedSets(string fault, string code) {
        byte[][] data = VolumeBytes("store");
        if (fault == "missing") data = new[] { data[0], data[2] };
        else if (fault == "reversed") Array.Reverse(data);
        else if (fault == "set identifier") data[1][32] ^= 1;
        else data[1][ReadOffset(data[1], 16)] ^= 1; // cbFile of the repeated member
        MemoryStream[] inputs = data.Select(bytes => new MemoryStream(bytes, writable: false)).ToArray();
        try {
            var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveInspector.OpenCabinetVolumes(inputs));
            Assert.StartsWith(code + ":", error.Message);
        } finally { foreach (MemoryStream input in inputs) input.Dispose(); }
    }

    [Fact]
    public void CorruptResidualLeavesSelectedCopyUntouchedAndVerificationIdentifiesTheFolder() {
        byte[][] data = VolumeBytes("store");
        // The middle cabinet's first CFDATA terminates a frame started in the first cabinet.
        data[1][107 + 8 + 2] ^= 1;
        using var first = new MemoryStream(data[0]);
        using var second = new MemoryStream(data[1]);
        using var third = new MemoryStream(data[2]);
        using var inspection = ArchiveInspector.OpenCabinetVolumes(new Stream[] { first, second, third });
        using var destination = new MemoryStream();
        destination.WriteByte(42);
        var error = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(1, destination));
        Assert.StartsWith("CAB_CHECKSUM:", error.Message);
        Assert.Equal(new byte[] { 42 }, destination.ToArray());
        Assert.Equal(new[] { ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Verified },
            inspection.Verify(new[] { 1, 2 }).Members.Select(member => member.Status));
    }

    [Theory]
    [InlineData("store", "tail.bin", -1, 0)]
    [InlineData("store", "tail.bin", 1, 107)]
    [InlineData("linked", "a.bin", 2, 83)]
    public void ExtractionPublishesOnlyAfterAllFoldersVerify(string caseName, string selected, int corruptVolume, int frameOffset) {
        byte[][] data = VolumeBytes(caseName);
        if (corruptVolume >= 0) data[corruptVolume][frameOffset + 8 + 2] ^= 1;
        using var first = new MemoryStream(data[0]);
        using var second = new MemoryStream(data[1]);
        using var third = new MemoryStream(data[2]);
        var volumes = new Stream[] { first, second, third };
        string parent = Path.Combine(Path.GetTempPath(), "officeimo-cab-set-" + Guid.NewGuid().ToString("N"));
        string destination = Path.Combine(parent, "extracted");
        Directory.CreateDirectory(parent);
        var options = new ArchiveExtractionOptions { IncludeFile = path => path == selected };
        try {
            if (corruptVolume >= 0) {
                var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.ExtractCabinetVolumes(volumes, destination, options));
                Assert.StartsWith("CAB_CHECKSUM:", error.Message);
                Assert.Empty(Directory.GetFileSystemEntries(parent));
            } else {
                ArchiveExtractionResult result = ArchiveExtractor.ExtractCabinetVolumes(volumes, destination, options);
                Assert.Equal(selected, Assert.Single(result.Files).RelativePath);
                Assert.Single(Directory.GetFiles(destination));
                using FileStream output = File.OpenRead(Path.Combine(destination, selected));
                Assert.Equal(ExpectedHash(caseName, selected), Hash(output));
            }
        } finally { Directory.Delete(parent, recursive: true); }
    }

    [Fact]
    public void SuppliedVolumeCountIsAdmittedBeforeConsumingStreams() {
        MemoryStream[] inputs = Volumes("linked");
        try {
            var error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
                ArchiveInspector.OpenCabinetVolumes(inputs, new ArchiveInspectionOptions { MaxCabinetCount = 2 }));
            Assert.Equal("MaxCabinetCount", error.LimitName);
            Assert.All(inputs, input => Assert.Equal(0, input.Position));
        } finally { foreach (MemoryStream input in inputs) input.Dispose(); }
    }

    [Theory]
    [InlineData(9)]
    [InlineData(8)]
    public void ThreePhysicalPiecesCountAsOneFrameAndAllConsumeDirectoryBudget(int directoryRecords) {
        MemoryStream[] inputs = Volumes("tiny");
        var options = new ArchiveInspectionOptions { MaxDirectoryRecords = directoryRecords, MaxEntryCount = 1 };
        try {
            if (directoryRecords == 8) {
                var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveInspector.OpenCabinetVolumes(inputs, options));
                Assert.Equal("MaxDirectoryRecords", error.LimitName);
            } else {
                using var inspection = ArchiveInspector.OpenCabinetVolumes(inputs, options);
                Assert.Equal("one.bin", Assert.Single(inspection.Entries).RawName);
                var plan = inspection.PlanRead(new[] { 0 });
                Assert.Equal(1, plan.CabinetFolderCount);
                Assert.Equal(1, plan.CabinetFrameCount);
                Assert.Equal(25000, plan.DecodedBytes);
                Assert.Equal(25000, plan.CompressedPayloadBytes);
                Assert.Equal(32768, plan.DecompressionWorkBytes);
            }
        } finally { foreach (MemoryStream input in inputs) input.Dispose(); }
    }

    [Theory]
    [InlineData(false, "MaxDecompressionWorkBytes")]
    [InlineData(true, "Operation.MaxDecompressionWorkBytes")]
    public void CabinetSetReadChecksCompleteFolderWorkBeforeDecodingAnyFrame(bool shared, string limit) {
        MemoryStream[] inputs = Volumes("store");
        try {
            const long oneFrame = 32776;
            var options = new ArchiveInspectionOptions();
            if (shared) options.OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxDecompressionWorkBytes = oneFrame });
            else options.MaxDecompressionWorkBytes = oneFrame;
            using var inspection = ArchiveInspector.OpenCabinetVolumes(inputs, options);
            var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.ReadMembers(new[] { 1 }, 172000));
            Assert.Equal(limit, error.LimitName);
            Assert.Equal(0, inspection.DecompressionWorkBytes);
            Assert.Equal(0, inspection.ResourceUsage.ExpandedBytes);
        } finally { foreach (MemoryStream input in inputs) input.Dispose(); }
    }

    private static byte[][] VolumeBytes(string caseName) => Directory.GetFiles(Path.Combine(FixtureRoot, caseName), "part*.cab")
        .OrderBy(path => path, StringComparer.Ordinal).Select(File.ReadAllBytes).ToArray();

    private static MemoryStream[] Volumes(string caseName) =>
        VolumeBytes(caseName).Select(bytes => new MemoryStream(bytes, writable: false)).ToArray();

    private static string ExpectedHash(string caseName, string member) => File.ReadLines(Path.Combine(FixtureRoot, "SHA256SUMS"))
        .Single(line => line.EndsWith("  ./" + caseName + "/" + member, StringComparison.Ordinal)).Substring(0, 64);

    private static string Hash(Stream stream) {
        using SHA256 algorithm = SHA256.Create();
        return BitConverter.ToString(algorithm.ComputeHash(stream)).Replace("-", "").ToLowerInvariant();
    }

    private static int ReadOffset(byte[] data, int index) => data[index] | data[index + 1] << 8 |
        data[index + 2] << 16 | data[index + 3] << 24;
}
