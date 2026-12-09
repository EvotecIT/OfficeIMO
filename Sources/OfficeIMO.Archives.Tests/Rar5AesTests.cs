namespace OfficeIMO.Archives.Tests;

public sealed class Rar5AesTests {
    private const string Password = "Archive-fixture-2026";
    private const string UnicodePassword = "Za\u017c\u00f3\u0142\u0107-\u9375-\U0001f642";
    private const string WrongPassword = "not-the-test-password";
    private const string Required = "RAR5_PASSWORD_REQUIRED";
    private const string Rejected = "RAR5_PASSWORD_REJECTED";

    [Theory]
    [InlineData("data-crc-store", "stored.bin,aligned.bin,empty.bin", false)]
    [InlineData("data-blake-store", "stored.bin,block-edge.bin", false)]
    [InlineData("headers-blake-store", "stored.bin,block-edge.bin", false)]
    [InlineData("data-crc-compressed", "compressed.bin", false)]
    [InlineData("headers-blake-compressed", "compressed.bin", false)]
    [InlineData("data-utf8-password", "stored.bin", true)]
    [InlineData("headers-utf8-password", "stored.bin", true)]
    [InlineData("control-data-exponent-0", "stored.bin", true)]
    [InlineData("control-data-exponent-16", "stored.bin", true)]
    [InlineData("control-data-nonzero-padding", "stored.bin", true)]
    public void ReadsIndependentlyVerifiedEncryptedPayloads(string archive, string expectedNames, bool useUnicodePassword) {
        IReadOnlyList<ArchiveMemberData> members = ArchiveFormatReader.ReadRar5(Fixture(archive + ".rar"),
            new ArchiveMemberReadOptions { Password = useUnicodePassword ? UnicodePassword : Password });

        Assert.Equal(expectedNames.Split(','), members.Select(member => member.RelativePath));
        foreach (ArchiveMemberData member in members)
            Assert.Equal(Fixture(member.RelativePath), member.Data);
    }

    [Theory]
    [InlineData("data-crc-store", "empty.bin", "absent", ArchiveVerificationStatus.PasswordRequired, Required)]
    [InlineData("data-crc-store", "stored.bin", "wrong", ArchiveVerificationStatus.PasswordRejected, Rejected)]
    [InlineData("data-utf8-password", "stored.bin", "decomposed-unicode", ArchiveVerificationStatus.PasswordRejected, Rejected)]
    [InlineData("control-data-altered-check-valid-digest", "stored.bin", "unicode",
        ArchiveVerificationStatus.PasswordRejected, Rejected)]
    [InlineData("control-data-damaged-ciphertext", "stored.bin", "unicode",
        ArchiveVerificationStatus.Invalid, "ARCHIVE_INTEGRITY")]
    public void VerificationDistinguishesMissingAndRejectedCredentialsFromCorruption(string archive, string name,
        string credentialCase, ArchiveVerificationStatus status, string code) {
        string? password = credentialCase switch {
            "absent" => null,
            "wrong" => WrongPassword,
            "unicode" => UnicodePassword,
            "decomposed-unicode" => UnicodePassword.Normalize(NormalizationForm.FormD),
            _ => throw new ArgumentOutOfRangeException(nameof(credentialCase))
        };
        using var source = new MemoryStream(Fixture(archive + ".rar"), writable: false);
        using var inspection = ArchiveInspector.Open(source, new ArchiveInspectionOptions { Password = password });
        var entry = Assert.Single(inspection.Entries, item => item.RawName == name);

        ArchiveMemberVerification outcome = Assert.Single(inspection.Verify(new[] { entry.Ordinal }).Members);
        Assert.Equal(status, outcome.Status);
        Assert.Equal(code, outcome.Code);
        Assert.Equal(ArchiveIntegrityChecks.None, outcome.IntegrityChecks);
        if (password != null) Assert.DoesNotContain(password, outcome.Message ?? string.Empty, StringComparison.Ordinal);
    }

    [Fact]
    public void VerificationReportsStructureAndChecksumForAKeyedBlakeMember() {
        using var source = new MemoryStream(Fixture("data-blake-store.rar"), writable: false);
        using var inspection = ArchiveInspector.Open(source, new ArchiveInspectionOptions { Password = Password });
        var entry = Assert.Single(inspection.Entries, item => item.RawName == "block-edge.bin");

        ArchiveMemberVerification outcome = Assert.Single(inspection.Verify(new[] { entry.Ordinal }).Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, outcome.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, outcome.IntegrityChecks);
    }

    [Fact]
    public void RejectsADamagedPasswordVerifierBeforeRequiringACredential() {
        var failure = Assert.Throws<ArchiveCorruptionException>(() =>
            ArchiveFormatReader.ReadRar5(Fixture("control-data-bad-check-digest.rar")));

        Assert.Contains("verifier", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("control-data-extra-padding-block")]
    [InlineData("control-data-truncated-ciphertext")]
    public void RejectsCiphertextOutsideTheExactPayloadExtent(string archive) {
        var options = new ArchiveMemberReadOptions { Password = UnicodePassword };
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ReadRar5(Fixture(archive + ".rar"), options));
    }

    [Fact]
    public void ReportsDamagedEncryptedHeaderAsCorruptionAfterPasswordMatches() {
        using var source = new MemoryStream(Fixture("control-header-damaged-iv.rar"), writable: false);
        var options = new ArchiveMemberReadOptions { Password = Password };

        var failure = Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ListRar5(source, options));
        Assert.Contains("byte offset", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RejectsAnExponentAboveTheSupportedProfileBeforeAskingForAPassword() {
        using var source = new MemoryStream(Fixture("control-data-exponent-255.rar"), writable: false);

        var failure = Assert.Throws<Rar5EncryptionNotSupportedException>(() => ArchiveFormatReader.ListRar5(source));
        Assert.Equal("stored.bin", failure.EntryName);
        Assert.Contains("exponent", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void CountsSelectedMemberKeyDerivationAgainstTheDecompressionBudget() {
        using var source = new MemoryStream(Fixture("control-data-exponent-16.rar"), writable: false);
        using var inspection = ArchiveInspector.Open(source, new ArchiveInspectionOptions {
            Password = UnicodePassword, MaxDecompressionWorkBytes = 32 * 1024
        });
        var entry = Assert.Single(inspection.Entries);

        var failure = Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.Verify(new[] { entry.Ordinal }));
        Assert.Equal(nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes), failure.LimitName);
    }

    [Fact]
    public void PublishesOnlyTheSelectedMemberFromEncryptedHeaders() {
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions {
            Password = Password,
            AllowedFormats = new[] { ArchiveFormat.Rar5 },
            IncludeFile = path => path == "aligned.bin"
        };

        ArchiveExtractionResult extraction = ArchiveExtractor.Extract(
            output.Package(Fixture("headers-crc-store.rar")), output.Destination, options);

        Assert.Equal("aligned.bin", Assert.Single(extraction.Files).RelativePath);
        Assert.Equal(Fixture("aligned.bin"), File.ReadAllBytes(Path.Combine(output.Destination, "aligned.bin")));
        Assert.False(File.Exists(Path.Combine(output.Destination, "stored.bin")));
        Assert.False(File.Exists(Path.Combine(output.Destination, "empty.bin")));
    }

    [Fact]
    public void RollsBackExtractionWhenEncryptedDataFailsItsChecksum() {
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { Password = UnicodePassword };

        Assert.Throws<ArchiveCorruptionException>(() =>
            ArchiveExtractor.Extract(output.Package(Fixture("control-data-damaged-ciphertext.rar")), output.Destination, options));
        Assert.False(Directory.Exists(output.Destination));
        Assert.Empty(Directory.GetDirectories(output.Root, ".officeimo-archive-*"));
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRar5Encryption", name));
}
