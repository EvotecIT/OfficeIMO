namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    [Theory]
    [InlineData("solid-state-with-new-tables", "66-64-5A")]
    [InlineData("stored-interleave-skips", "66-64-5A")]
    [InlineData("empty-installs-tables-and-retains-last", "66-64-5A")]
    [InlineData("carry-third-recent-distance", "5A-5A")]
    [InlineData("carry-raw-filter-history", "FF-FE-FD-FC")]
    [InlineData("solid-filter-local-position", "68-64-72-E8-1C-00-00-00")]
    [InlineData("window-shrink-above-new-cap", "05-06-07-08-09")]
    [InlineData("reset-to-larger-window", "05-06-07-08-09")]
    public void ReadsRequiredSolidStateWhenOnlyTheDependentFileIsSelected(string fixture, string expected) {
        var options = new ArchiveMemberReadOptions { IncludeFile = path => path == "z.bin" };
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRar5(Fixture(fixture + ".rar"), options));
        Assert.Equal("z.bin", member.RelativePath);
        Assert.Equal(expected, BitConverter.ToString(member.Data));
    }

    [Fact]
    public void PlansAndDecodesASharedSolidPrefixOnceWhileReturningRequestedOrder() {
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 22, MaxSelectedBytes = 22 });
        using var source = new MemoryStream(Fixture("solid-tables-and-state.rar"), writable: false);
        using var inspection = ArchiveInspector.Open(source, new ArchiveInspectionOptions { OperationBudget = budget });
        int[] ordinals = { 1, 0 };
        ArchiveReadPlan plan = inspection.PlanRead(ordinals);
        Assert.Equal(11, plan.SelectedBytes);
        Assert.Equal(11, plan.DecodedBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        Assert.Equal(0, budget.Usage.SelectedBytes);

        using ArchiveReadBatch result = inspection.ReadMembers(ordinals, 11);
        Assert.Equal(11, result.DecodedBytes);
        Assert.Equal(11, result.SelectedBytes);
        Assert.Equal(11, budget.Usage.ExpandedBytes);
        Assert.Equal(11, budget.Usage.SelectedBytes);
        Assert.Equal(plan.DecompressionWorkBytes, result.DecompressionWorkBytes);
        Assert.Collection(result.Members,
            last => AssertSolidMember(last, "z.bin", "fdZ"),
            first => AssertSolidMember(first, "a.bin", "abcdefde"));
        Assert.All(inspection.Verify(ordinals).Members,
            member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        Assert.Equal(22, budget.Usage.ExpandedBytes);
        Assert.Equal(22, budget.Usage.SelectedBytes);
    }

    [Fact]
    public void ChargesUnselectedPredecessorsToExpansionBeforeCopying() {
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 10, MaxSelectedBytes = 3 });
        using var source = new MemoryStream(Fixture("solid-tables-and-state.rar"), writable: false);
        using var inspection = ArchiveInspector.Open(source, new ArchiveInspectionOptions { OperationBudget = budget });
        ArchiveReadPlan plan = inspection.PlanRead(new[] { 1 });
        Assert.Equal(3, plan.SelectedBytes);
        Assert.Equal(11, plan.DecodedBytes);
        using var destination = new MemoryStream();
        destination.WriteByte(42);

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.CopyTo(1, destination));
        Assert.Equal("Operation.MaxExpandedBytes", error.LimitName);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        Assert.Equal(0, budget.Usage.SelectedBytes);
        Assert.Equal(new byte[] { 42 }, destination.ToArray());
    }

    [Fact]
    public void DeferredEntryLimitStillDecodesAndChargesAnOversizedSolidPredecessor() {
        using var source = new MemoryStream(Fixture("solid-tables-and-state.rar"), writable: false);
        var strict = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveInspector.Open(source, new ArchiveInspectionOptions { MaxEntryBytes = 3 }));
        Assert.Equal(nameof(ArchiveInspectionOptions.MaxEntryBytes), strict.LimitName);

        var budget = new ArchiveOperationBudget();
        using var inspection = ArchiveInspector.Open(source, new ArchiveInspectionOptions {
            MaxEntryBytes = 3,
            MaxExpandedBytes = 11,
            DeferRar5EntrySizeLimitUntilRead = true,
            OperationBudget = budget
        });
        Assert.Equal(8, inspection.Entries[0].Length);
        foreach (Action readOversized in new Action[] {
            () => inspection.PlanRead(new[] { 0 }),
            () => inspection.OpenRead(0),
            () => inspection.CopyTo(0, Stream.Null)
        }) {
            var error = Assert.Throws<OfficeInspectionResourceLimitException>(readOversized);
            Assert.Equal(nameof(ArchiveInspectionOptions.MaxEntryBytes), error.LimitName);
        }

        ArchiveReadPlan plan = inspection.PlanRead(new[] { 1 });
        Assert.Equal(3, plan.SelectedBytes);
        Assert.Equal(11, plan.DecodedBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        long workBefore = budget.Usage.DecompressionWorkBytes;

        using ArchiveReadBatch result = inspection.ReadMembersToTemporaryStorage(new[] { 1 }, 3);

        AssertSolidMember(Assert.Single(result.Members), "z.bin", "fdZ");
        Assert.Equal(3, budget.Usage.SelectedBytes);
        Assert.Equal(11, budget.Usage.ExpandedBytes);
        Assert.True(budget.Usage.DecompressionWorkBytes - workBefore >= plan.DecompressionWorkBytes);
    }

    [Fact]
    public void CorruptPredecessorStopsDependentPublication() {
        using var source = new MemoryStream(Fixture("unfinished-filter-before-member-boundary.rar"), writable: false);
        using var inspection = ArchiveInspector.Open(source);
        using var output = new MemoryStream();
        Assert.True(inspection.Entries[1].CanRead);

        var error = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(1, output));
        Assert.Contains("a.bin", error.Message, StringComparison.Ordinal);
        Assert.Contains("filter region", error.Message, StringComparison.Ordinal);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void ReadsASecondSolidGroupWithoutTouchingCorruptEarlierPackedData() {
        byte[] bytes = Fixture("reset-after-two.rar");
        bytes[44] ^= 0x20; // Reserved bit in the first group's first compressed block.
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ReadRar5(bytes));

        var options = new ArchiveMemberReadOptions { IncludeFile = path => path == "d.bin" };
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRar5(bytes, options));
        Assert.Equal("d.bin", member.RelativePath);
        using var content = new MemoryStream(member.Data, writable: false);
        Assert.Equal("5a1d1a0fd4dc82c0eb2d1710b887a3f641772304f52bacb064a71e938a9e1c25", Sha256(content));
    }

    [Fact]
    public void RejectsASolidContinuationWithNoGroupStarter() {
        byte[] bytes = Fixture("missing-solid-predecessor.rar");
        using var source = new MemoryStream(bytes, writable: false);
        Assert.False(Assert.Single(ArchiveFormatReader.InspectRar5(source).Entries).CanRead);
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ReadRar5(bytes));
        Assert.Contains("no preceding compressed group", error.Message, StringComparison.Ordinal);
        source.Position = 0;
        using var inspection = ArchiveInspector.Open(source);
        ArchiveMemberVerification outcome = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, outcome.Status);
        Assert.Equal("RAR5_STRUCTURE", outcome.Code);
        Assert.Throws<ArchiveCorruptionException>(() => inspection.PlanRead(new[] { 0 }));
        Assert.Throws<ArchiveCorruptionException>(() => inspection.OpenRead(0));
        using var output = new MemoryStream();
        Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(0, output));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void VerifiesTheSolidStarterEvenWhenALaterMemberFailsItsChecksum() {
        byte[] bytes = Fixture("solid-tables-and-state.rar");
        CorruptSolidTailChecksum(bytes);
        using var source = new MemoryStream(bytes, writable: false);
        using var inspection = ArchiveInspector.Open(source);
        int[] ordinals = { 1, 0 };
        ArchiveVerificationResult report = inspection.Verify(ordinals);
        Assert.Collection(report.Members, last => {
            Assert.Equal("z.bin", last.Entry.RawName);
            Assert.Equal(ArchiveVerificationStatus.Invalid, last.Status);
        }, first => {
            Assert.Equal("a.bin", first.Entry.RawName);
            Assert.Equal(ArchiveVerificationStatus.Verified, first.Status);
        });
        Assert.Throws<ArchiveCorruptionException>(() => inspection.ReadMembers(ordinals, 11));
    }

    private static void CorruptSolidTailChecksum(byte[] bytes) {
        int crc = Find(bytes, new byte[] { 0xc9, 0x78, 0x34, 0x39 });
        ReplaceAndRefreshHeader(bytes, crc, new byte[] { 0xc8 });
    }

    [Theory]
    [InlineData("window-grow-match-fits-original-cap", "larger than its group starter")]
    [InlineData("stored-with-clear-solid-bit", "stored file with a clear solid bit")]
    public void RefusesUnqualifiedSolidContextWithoutHidingOtherFiles(string fixture, string reason) {
        byte[] bytes = Fixture(fixture + ".rar");
        using var source = new MemoryStream(bytes, writable: false);
        Rar5ArchiveInfo inventory = ArchiveFormatReader.InspectRar5(source);
        Assert.True(inventory.Entries[0].CanRead);
        Assert.False(inventory.Entries.Last().CanRead);
        var error = Assert.Throws<Rar5CompressionNotSupportedException>(() => ArchiveFormatReader.ReadRar5(bytes));
        Assert.Contains(reason, error.Message, StringComparison.Ordinal);
    }

    private static void AssertSolidMember(ArchiveReadMember member, string path, string expected) {
        Assert.Equal(path, member.Entry.RawName);
        using var input = new StreamReader(member.Content, Encoding.ASCII, false, 128, leaveOpen: true);
        Assert.Equal(expected, input.ReadToEnd());
    }
}
