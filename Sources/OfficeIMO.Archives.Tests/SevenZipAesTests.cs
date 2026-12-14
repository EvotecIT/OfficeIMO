namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipAesTests {
    private const string Password = "Orbit!Fixture";
    private const string UnicodePassword = "Za\u017c\u00f3\u0142\u0107-e\u0301-\U0001f52d";
    private const string WrongPassword = "KnownWrong";

    [Theory]
    [InlineData("data-copy", "empty,plain")]
    [InlineData("data-aligned", "aligned")]
    [InlineData("data-lzma", "plain,repeat")]
    [InlineData("data-bzip2", "plain,repeat")]
    [InlineData("header-copy", "empty,plain")]
    [InlineData("empty-data", "empty")]
    [InlineData("empty-header", "empty")]
    [InlineData("unicode-header", "plain", "unicode")]
    [InlineData("hand-absent-props", "plain")]
    [InlineData("hand-empty-props", "plain")]
    [InlineData("hand-zero-power", "plain")]
    [InlineData("hand-salt-only", "plain")]
    [InlineData("hand-iv-only", "plain")]
    [InlineData("hand-salt-and-iv", "plain", "unicode")]
    [InlineData("hand-unequal-geometry", "plain")]
    [InlineData("hand-salt-nibble-without-flag", "plain")]
    [InlineData("hand-iv-nibble-without-flag", "plain")]
    [InlineData("hand-direct-key", "plain", "direct")]
    [InlineData("hand-direct-key-zero-extension", "plain", "short")]
    [InlineData("hand-empty-password", "plain", "empty")]
    [InlineData("hand-zero-cipher-extent", "empty")]
    [InlineData("hand-nonzero-padding", "plain")]
    [InlineData("hand-same-password", "plain")]
    [InlineData("hand-folder-crc-only", "plain")]
    public void ReadsExactIndependentPayload(string fixture, string expected, string credential = "ordinary") {
        string password = credential switch {
            "unicode" => UnicodePassword,
            "direct" => "0123456789-Long-key-inert",
            "short" => "a",
            "empty" => "",
            _ => Password
        };
        var members = ArchiveFormatReader.ReadSevenZip(Fixture(fixture + ".7z"), new ArchiveMemberReadOptions { Password = password });
        string[] payloads = expected.Split(',');
        Assert.Equal(payloads.Length, members.Count);
        for (int index = 0; index < payloads.Length; index++)
            Assert.Equal(Fixture(payloads[index] + ".bin"), members[index].Data);
    }

    [Fact]
    public void ReadsAndVerifiesSolidEncryptedMembersInRequestedOrder() {
        using var source = new MemoryStream(Fixture("header-compressed.7z"), writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = Password });
        int plain = inspection.Entries.Single(entry => entry.RawName == "plain.bin").Ordinal;
        int repeat = inspection.Entries.Single(entry => entry.RawName == "repeat.bin").Ordinal;
        int[] order = { repeat, plain };
        ArchiveReadPlan plan = inspection.PlanRead(order);
        Assert.Equal(1, plan.SevenZipFolderCount);
        using ArchiveReadBatch result = inspection.ReadMembers(order, plan.SelectedBytes);
        Assert.Equal(order, result.Members.Select(member => member.Entry.Ordinal));
        Assert.Equal(Fixture("repeat.bin"), Read(result.Members[0].Content));
        Assert.Equal(Fixture("plain.bin"), Read(result.Members[1].Content));
        Assert.All(inspection.Verify(order).Members, member => {
            Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
            Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, member.IntegrityChecks);
        });
    }

    [Fact]
    public void StagedSolidReadReportsFirstRequestedMemberWhenPasswordIsRejected() {
        using var source = new MemoryStream(Fixture("data-lzma.7z"), writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = WrongPassword });
        int plain = inspection.Entries.Single(entry => entry.RawName == "plain.bin").Ordinal;
        int repeat = inspection.Entries.Single(entry => entry.RawName == "repeat.bin").Ordinal;
        int[] order = { repeat, plain };
        ArchiveReadPlan plan = inspection.PlanRead(order);
        Assert.Equal(1, plan.SevenZipFolderCount);

        var failure = Assert.Throws<OfficePasswordException>(() => {
            using var batch = inspection.ReadMembers(order, plan.SelectedBytes, ArchiveMemberStorage.TemporaryFile);
        });
        Assert.Equal(OfficePasswordFailureReason.Incorrect, failure.Reason);
        Assert.Equal("repeat.bin", failure.EntryName);
    }

    [Fact]
    public void DistinguishesAbsentFromRejectedCredentialsWithoutPublishingCopy() {
        using var source = new MemoryStream(Fixture("hand-empty-password.7z"), writable: false);
        using var missing = ArchiveReader.Open(source);
        var entry = Assert.Single(missing.Entries);
        Assert.Equal("7Z_PASSWORD_REQUIRED", entry.Diagnostic?.Code);
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => missing.PlanRead(new[] { entry.Ordinal })).Reason);
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => missing.OpenRead(entry.Ordinal)).Reason);
        ArchiveMemberVerification outcome = Assert.Single(missing.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Unsupported, outcome.Status);
        Assert.Equal("7Z_PASSWORD_REQUIRED", outcome.Code);

        using var wrong = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = WrongPassword });
        using var destination = new MemoryStream();
        destination.WriteByte(0x82);
        var failure = Assert.Throws<OfficePasswordException>(() => wrong.CopyTo(entry.Ordinal, destination));
        Assert.Equal(OfficePasswordFailureReason.Incorrect, failure.Reason);
        Assert.DoesNotContain(WrongPassword, failure.Message);
        Assert.Equal(new byte[] { 0x82 }, destination.ToArray());
        Assert.Equal("7Z_PASSWORD_REJECTED", Assert.Single(wrong.Verify().Members).Code);
    }

    [Theory]
    [InlineData("unicode-header", "Za\u017c\u00f3\u0142\u0107-\u00e9-\U0001f52d")]
    [InlineData("hand-different-password", "Independent-data-key")]
    [InlineData("hand-plaintext-crc-bad", Password)]
    [InlineData("hand-folder-crc-only", WrongPassword)]
    public void ReportsUnverifiedHeaderOrPayloadAsPasswordFailure(string fixture, string password) {
        var failure = Assert.Throws<OfficePasswordException>(() => ArchiveFormatReader.ReadSevenZip(Fixture(fixture + ".7z"),
            new ArchiveMemberReadOptions { Password = password }));
        Assert.Equal(OfficePasswordFailureReason.Incorrect, failure.Reason);
        Assert.Null(failure.InnerException);
    }

    [Theory]
    [InlineData("hand-next-crc-bad")]
    [InlineData("hand-packed-crc-bad")]
    [InlineData("hand-excess-packed")]
    [InlineData("hand-partial-cipher-block")]
    [InlineData("hand-oversized-props")]
    [InlineData("hand-short-props")]
    [InlineData("hand-truncated-iv")]
    [InlineData("hand-truncated-archive")]
    public void RefusesMalformedStoredDataBeforeNeedingACredential(string fixture) =>
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ReadSevenZip(Fixture(fixture + ".7z")));

    [Fact]
    public void VerificationReportsDamagedStoredPackWithoutACredential() {
        using var source = new MemoryStream(Fixture("hand-packed-crc-bad.7z"), writable: false);
        using var inspection = ArchiveReader.Open(source);
        ArchiveMemberVerification outcome = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, outcome.Status);
        Assert.Equal("ARCHIVE_INTEGRITY", outcome.Code);
    }

    [Theory]
    [InlineData("hand-packed-crc-bad", true)]
    [InlineData("hand-zero-power", false)]
    public void StoredPackIntegrityTakesPrecedenceOverThePasswordLengthLimit(string fixture, bool damaged) {
        byte[] bytes = Fixture(fixture + ".7z");
        string password = new('x', 1025);
        using var source = new MemoryStream(bytes, writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = password });
        ArchiveEntry entry = Assert.Single(inspection.Entries);
        int[] selection = { entry.Ordinal };
        Action[] reads = {
            () => ArchiveFormatReader.ReadSevenZip(bytes, new ArchiveMemberReadOptions { Password = password }),
            () => inspection.OpenRead(entry.Ordinal).Dispose(),
            () => inspection.CopyTo(entry.Ordinal, Stream.Null),
            () => inspection.ReadMembers(selection, entry.Length).Dispose()
        };
        if (damaged) {
            foreach (Action read in reads)
                Assert.Contains("packed stream checksum", Assert.Throws<ArchiveCorruptionException>(read).Message);
            ArchiveMemberVerification outcome = Assert.Single(inspection.Verify(selection).Members);
            Assert.Equal(ArchiveVerificationStatus.Invalid, outcome.Status);
            Assert.Equal("ARCHIVE_INTEGRITY", outcome.Code);
        } else {
            const string limit = "MaxSevenZipPasswordCodeUnits";
            foreach (Action read in reads)
                Assert.Equal(limit, Assert.Throws<OfficeLimitExceededException>(read).LimitName);
            Assert.Equal(limit, Assert.Throws<OfficeLimitExceededException>(() => inspection.Verify(selection)).LimitName);
        }
        Assert.Equal(entry.Length, inspection.PlanRead(selection).SelectedBytes);
    }

    [Fact]
    public void RequiresDecodedCrcCoverageAndCanReadHeaderWithDistinctDataCredential() {
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ReadSevenZip(Fixture("hand-no-plaintext-crc.7z"),
            new ArchiveMemberReadOptions { Password = Password }));
        using var source = new MemoryStream(Fixture("hand-different-password.7z"), writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = Password });
        Assert.Single(inspection.Entries);
        Assert.Equal("7Z_PASSWORD_REJECTED", Assert.Single(inspection.Verify().Members).Code);
    }

    [Fact]
    public void ExtractionPublishesOnlyAfterVerifiedDecryption() {
        using var scope = new ArchiveFixtures();
        string archive = Path.Combine(scope.Root, "encrypted.7z");
        File.WriteAllBytes(archive, Fixture("header-compressed.7z"));
        var options = new ArchiveExtractionOptions { Password = WrongPassword };
        Assert.Throws<OfficePasswordException>(() => ArchiveReader.Extract(archive, scope.Destination, options));
        Assert.False(Directory.Exists(scope.Destination));
        options.Password = Password;
        options.IncludeFile = path => path == "repeat.bin";
        var extracted = ArchiveReader.Extract(archive, scope.Destination, options);
        Assert.Equal("repeat.bin", Assert.Single(extracted.Files).RelativePath);
        Assert.False(File.Exists(Path.Combine(scope.Destination, "plain.bin")));
        Assert.Equal(Fixture("repeat.bin"), File.ReadAllBytes(Path.Combine(scope.Destination, "repeat.bin")));
    }

    [Fact]
    public void ChargesKeyWorkOnceAcrossReadsOfTheSameArchive() {
        byte[] source = Fixture("data-copy.7z");
        var limited = new ArchiveMemberReadOptions { Password = Password, MaxDecompressionWorkBytes = 100_000 };
        Assert.Equal(nameof(ArchiveMemberReadOptions.MaxDecompressionWorkBytes),
            Assert.Throws<OfficeLimitExceededException>(() => ArchiveFormatReader.ReadSevenZip(source, limited)).LimitName);

        using var stream = new MemoryStream(source, writable: false);
        using var inspection = ArchiveReader.Open(stream, new ArchiveReaderOptions {
            Password = Password, MaxDecompressionWorkBytes = 20_000_000
        });
        int ordinal = inspection.Entries.Single(entry => entry.RawName == "plain.bin").Ordinal;
        int[] selection = { ordinal };
        ArchiveReadPlan beforeKey = inspection.PlanRead(selection);
        using (Stream decoded = inspection.OpenRead(ordinal))
            Assert.Equal(Fixture("plain.bin"), Read(decoded));
        ArchiveReadPlan afterKey = inspection.PlanRead(selection);
        Assert.True(beforeKey.DecompressionWorkBytes > afterKey.DecompressionWorkBytes);

        long workBeforeRepeatedReads = inspection.DecompressionWorkBytes;
        const int repeats = 12;
        for (int attempt = 0; attempt < repeats; attempt++) {
            using Stream decoded = inspection.OpenRead(ordinal);
            Assert.Equal(Fixture("plain.bin"), Read(decoded));
        }
        Assert.Equal(repeats * afterKey.DecompressionWorkBytes, inspection.DecompressionWorkBytes - workBeforeRepeatedReads);
    }

    [Fact]
    public void PlansAndReadsTwelveIndependentFoldersWithinOneKeyBudget() {
        using var source = new MemoryStream(Fixture("nonsolid-same-key.7z"), writable: false);
        const long maximumWork = 20_000_000;
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions {
            Password = Password, MaxDecompressionWorkBytes = maximumWork,
            OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxDecompressionWorkBytes = maximumWork })
        });
        int[] ordinals = inspection.Entries.Select(entry => entry.Ordinal).ToArray();
        ArchiveReadPlan plan = inspection.PlanRead(ordinals);
        Assert.Equal(12, plan.SevenZipFolderCount);
        Assert.InRange(plan.DecompressionWorkBytes, 18_000_000, maximumWork);

        using ArchiveReadBatch result = inspection.ReadMembers(ordinals, 12 * 33);
        Assert.Equal(12, result.Members.Count);
        using var hash = System.Security.Cryptography.SHA256.Create();
        for (byte index = 0; index < result.Members.Count; index++) {
            var member = result.Members[index];
            Assert.Equal($"file-{index:D2}.bin", member.Entry.RawName);
            byte[] expected = hash.ComputeHash(new byte[] { index, 0, 0, 0 });
            Assert.Equal(expected.Concat(new[] { index }).ToArray(), Read(member.Content));
        }
        Assert.Equal(plan.DecompressionWorkBytes, result.DecompressionWorkBytes);
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipAes", name));

    private static byte[] Read(Stream source) {
        using var target = new MemoryStream();
        source.CopyTo(target);
        return target.ToArray();
    }
}
