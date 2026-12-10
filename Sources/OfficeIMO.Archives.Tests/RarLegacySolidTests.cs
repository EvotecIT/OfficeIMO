using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacySolidTests {
    private const int NativeMemberLength = 16_412;
    private const string NativeMemberHash = "4907ad127c9dcce4b4d9d283446e3ae847e7d1bede76d37007cc41329f6ec61f";
    private const string SolidContinuationHash = "64f62ae1f003a4fb9c61e5ee72334dd96ed6d8a9d204ce0094061055223d117c";
    private const string LowRepeatContinuationHash = "ebdc987f2ce2ff7d9e93c2dd5f0f59529b80ee329b1be496930e0ee13e1508aa";
    private static readonly Dictionary<string, (string Name, int Length, string Hash)> ContinuationEvidence = new() {
        ["native-store-interleaved"] = ("C-RESET.BIN", NativeMemberLength, NativeMemberHash),
        ["authored-terminal-01-new-base"] = ("B-NEXT.BIN", 29, SolidContinuationHash),
        ["authored-terminal-01-new-delta"] = ("B-NEXT.BIN", 29, SolidContinuationHash),
        ["authored-direct-low-remaining-9"] = ("C-RESET.BIN", 100, LowRepeatContinuationHash),
        ["authored-store-low-remaining-9"] = ("C-RESET.BIN", 100, LowRepeatContinuationHash),
        ["authored-new-table-low-resets"] = ("B-NEXT.BIN", 10, "936e3eea8f83efd9fe80f39bca64a671f90fa60768247287b08819497ab8491b"),
        ["authored-window-65536-across-boundary"] = ("B-NEXT.BIN", 22, "0c2f4d73a9e0955d09e0e3e0e397f2ca71cdb481fef712387ffe2438f5f9fa7c")
    };

    [Fact]
    public void StagesSolidMembersInRequestOrderWithoutDecodingSharedPredecessorsTwice() {
        const long selectedBytes = 6 + 15 + 5;
        const long decodedBytes = 13 + selectedBytes;
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits {
            MaxSelectedBytes = selectedBytes,
            MaxExpandedBytes = decodedBytes
        });
        using var inspection = ArchiveReader.Open(Fixture("independent-direct-chain-next-reset-00"),
            new ArchiveReaderOptions { OperationBudget = budget });
        int[] ordinals = { 2, 3, 1 };
        long workBefore = budget.Usage.DecompressionWorkBytes;

        ArchiveReadPlan plan = inspection.PlanRead(ordinals);

        Assert.Equal(ordinals, plan.Entries.Select(entry => entry.Ordinal));
        Assert.Equal(selectedBytes, plan.SelectedBytes);
        Assert.Equal(decodedBytes, plan.DecodedBytes);
        Assert.Equal(119 + 3 + 3 + 119, plan.CompressedPayloadBytes);
        Assert.Equal(0, budget.Usage.SelectedBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        Assert.Equal(workBefore, budget.Usage.DecompressionWorkBytes);

        using var batch = inspection.ReadMembers(ordinals, selectedBytes, ArchiveMemberStorage.TemporaryFile);

        Assert.Equal(selectedBytes, batch.SelectedBytes);
        Assert.Equal(decodedBytes, batch.DecodedBytes);
        Assert.Equal(selectedBytes, budget.Usage.SelectedBytes);
        Assert.Equal(decodedBytes, budget.Usage.ExpandedBytes);
        Assert.Equal(batch.DecompressionWorkBytes, budget.Usage.DecompressionWorkBytes - workBefore);
        Assert.True(batch.DecompressionWorkBytes >= plan.DecompressionWorkBytes);
        Assert.Collection(batch.Members,
            member => AssertContent(member, "THIRD.BIN", 6, "6cd66ee2c7f1be86fc39129317b96d7db00ef00fdaaf63741d031379b456d3e5"),
            member => AssertContent(member, "RESET.BIN", 15, "b8405e9e865880e8bf7fdcbf46e330c588d984285ab33870b245d44df69ed93f"),
            member => AssertContent(member, "SECOND.BIN", 5, "e87081683c6aeec3327d2a0869d8d85c9c98adbd8c55e256078c089ceb7c7f73"));
    }

    [Theory]
    [InlineData(false, nameof(ArchiveOperationLimits.MaxExpandedBytes))]
    [InlineData(true, nameof(ArchiveOperationLimits.MaxDecompressionWorkBytes))]
    public void PreflightsTheUnselectedSolidPredecessorBeforeChargingTheRead(bool limitWork, string limitName) {
        string path = Fixture("native-s2-groups");
        int[] ordinals = { 3 };
        using var reference = ArchiveReader.Open(path);
        ArchiveReadPlan plan = reference.PlanRead(ordinals);
        Assert.Equal("D-NEXT.BIN", Assert.Single(plan.Entries).RawName);
        Assert.Equal(NativeMemberLength, plan.SelectedBytes);
        Assert.Equal(2 * NativeMemberLength, plan.DecodedBytes);
        Assert.Equal(14_395 + 59, plan.CompressedPayloadBytes);
        Assert.True(plan.DecompressionWorkBytes > 0);

        var limits = new ArchiveOperationLimits { MaxSelectedBytes = plan.SelectedBytes, MaxExpandedBytes = plan.DecodedBytes };
        if (limitWork)
            limits.MaxDecompressionWorkBytes = reference.ResourceUsage.DecompressionWorkBytes + plan.DecompressionWorkBytes - 1;
        else
            limits.MaxExpandedBytes--;
        var budget = new ArchiveOperationBudget(limits);
        using var limited = ArchiveReader.Open(path, new ArchiveReaderOptions { OperationBudget = budget });
        long openingWork = budget.Usage.DecompressionWorkBytes;

        var failure = Assert.Throws<OfficeInspectionResourceLimitException>(() => {
            using var batch = limited.ReadMembers(ordinals, plan.SelectedBytes, ArchiveMemberStorage.TemporaryFile);
        });

        Assert.Equal("Operation." + limitName, failure.LimitName);
        Assert.Equal(0, budget.Usage.SelectedBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        Assert.Equal(openingWork, budget.Usage.DecompressionWorkBytes);
    }

    [Fact]
    public void VerifyPreservesEarlierSuccessAndContinuesAfterASolidMemberChecksumFailure() {
        using var inspection = ArchiveReader.Open(Fixture("control-dependent-data-crc"));

        ArchiveVerificationResult report = inspection.Verify(new[] { 1, 0, 2 });

        Assert.Equal(new[] { "B-NEXT.BIN", "A-FIRST.BIN", "C-RESET.BIN" }, report.Members.Select(member => member.Entry.RawName));
        Assert.Equal(new[] { ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Verified, ArchiveVerificationStatus.Verified },
            report.Members.Select(member => member.Status));
        Assert.Equal("ARCHIVE_INTEGRITY", report.Members[0].Code);
        Assert.Contains("checksum", report.Members[0].Message!, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void InvalidSolidPredecessorPreventsPublicationAndLeavesTheNextGroupReadable() {
        using var inspection = ArchiveReader.Open(Fixture("control-first-data-crc"));
        using var destination = new MemoryStream();
        destination.WriteByte(0x71);

        var failure = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(1, destination));

        Assert.Contains("checksum", failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());
        using Stream reset = inspection.OpenRead(2);
        Assert.Equal("d30a153da5ef31478f536ec9dbe1182fd5ad1d9dd6376199aaba9cbf31eff2ff", Digest(reset));
    }

    [Fact]
    public void BypassesUnselectedStoreAndRejectsItsInvalidChecksumWhenSelected() {
        using var inspection = ArchiveReader.Open(Fixture("control-opaque-store-data-crc"));
        int[] continuation = { 2 };
        ArchiveReadPlan plan = inspection.PlanRead(continuation);
        Assert.Equal(29, plan.SelectedBytes);
        Assert.Equal(1_065 + 29, plan.DecodedBytes);
        Assert.Equal(1_206 + 23, plan.CompressedPayloadBytes);

        using var batch = inspection.ReadMembers(continuation, 29, ArchiveMemberStorage.TemporaryFile);

        Assert.Equal(1_065 + 29, batch.DecodedBytes);
        AssertContent(Assert.Single(batch.Members), "C-RESET.BIN", 29, SolidContinuationHash);
        using var destination = new MemoryStream();
        destination.WriteByte(0x71);
        var failure = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(1, destination));
        Assert.Contains("checksum", failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());
    }

    public static TheoryData<string> ContinuationFixtures {
        get {
            var cases = new TheoryData<string>();
            foreach (string fixture in ContinuationEvidence.Keys) cases.Add(fixture);
            return cases;
        }
    }

    [Theory]
    [MemberData(nameof(ContinuationFixtures))]
    public void ReadsASelectedContinuationAcrossQualifiedSolidStateBoundaries(string fixture) {
        var (name, length, hash) = ContinuationEvidence[fixture];
        using var source = File.OpenRead(Fixture(fixture));
        var options = new ArchiveMemberReadOptions { IncludeFile = path => path == name };

        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRarLegacy(source, options));

        Assert.Equal(name, member.RelativePath);
        Assert.Equal(length, member.Data.Length);
        using var content = new MemoryStream(member.Data, writable: false);
        Assert.Equal(hash, Digest(content));
    }

    private static void AssertContent(ArchiveReadMember member, string name, int length, string hash) {
        Assert.Equal(name, member.Entry.RawName);
        Assert.Equal(length, member.Content.Length);
        Assert.Equal(hash, Digest(member.Content));
    }

    private static string Digest(Stream source) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(source)).Replace("-", "").ToLowerInvariant();
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "solid-v29", name + ".rar");
}
