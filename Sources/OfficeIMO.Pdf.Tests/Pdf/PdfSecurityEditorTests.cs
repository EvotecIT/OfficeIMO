using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfSecurityEditorTests {
    [Fact]
    public void EncryptExistingPdfDefaultsToAes256AndPreservesDocumentContent() {
        byte[] source = PdfRewritePreservationTestSupport.BuildPreservationProofPdf();
        var encryption = new PdfStandardEncryptionOptions("new-open") {
            OwnerPassword = "new-owner",
            AllowedPermissions = PdfStandardPermissions.Print | PdfStandardPermissions.CopyContents
        };

        PdfSecurityMutationResult result = PdfSecurityEditor.Encrypt(source, encryption);
        PdfDocumentInfo output = PdfInspector.Inspect(result.Pdf, new PdfLoadOptions { Password = "new-open" });

        Assert.Equal(PdfSecurityMutationKind.Encrypt, result.Kind);
        Assert.Equal(PdfMutationExecutionMode.FullRewrite, result.MutationPlan.ExecutionMode);
        Assert.True(result.PreservationReport.IsPreserved, result.PreservationReport.Summary);
        Assert.True(result.IsEncrypted);
        Assert.Equal(6, output.Security.EncryptionRevision);
        Assert.Equal(256, output.Security.EncryptionLengthBits);
        Assert.Equal(PdfStandardPermissions.Print | PdfStandardPermissions.CopyContents, output.Security.AllowedStandardPermissions);
        Assert.Equal(result.PreservationReport.Original.PageCount, output.PageCount);
        Assert.Equal(result.PreservationReport.Original.Attachments.Count, output.Attachments.Count);
        Assert.Equal(result.PreservationReport.Original.Bookmarks.Count, output.Bookmarks.Count);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => PdfInspector.Inspect(result.Pdf, new PdfLoadOptions { Password = "wrong" })).Reason);
    }

    [Fact]
    public void DecryptRequiresOwnerPasswordAndProducesReadablePlaintext() {
        byte[] encrypted = PdfDocument.Create(new PdfCreateOptions().Encryption("open", "owner"))
            .WithInfo(title: "Owner-authorized source")
            .Paragraph(paragraph => paragraph.AddText("Owner-only decryption proof"))
            .ToBytes();

        PdfMutationPlan userPlan = PdfMutationPlanner.Plan(
            encrypted,
            PdfMutationOperation.ChangeEncryption,
            new PdfLoadOptions { Password = "open" });
        PdfOperationResult<PdfSecurityMutationResult> refused = PdfDocument.Load(encrypted, new PdfLoadOptions { Password = "open" }).DecryptResult("open");
        PdfSecurityMutationResult result = PdfSecurityEditor.Decrypt(encrypted, "owner");

        Assert.Equal(PdfPasswordAuthenticationRole.User, userPlan.Preflight.Probe.Security.PasswordAuthenticationRole);
        Assert.Equal(PdfMutationExecutionMode.Blocked, userPlan.ExecutionMode);
        Assert.Contains("FullRewrite.Encryption.OwnerAuthorizationRequired", userPlan.BlockerCodes);
        Assert.False(refused.Succeeded);
        Assert.False(result.IsEncrypted);
        Assert.Equal(PdfPasswordAuthenticationRole.Owner, result.SourceSecurity.PasswordAuthenticationRole);
        Assert.True(result.PreservationReport.IsPreserved, result.PreservationReport.Summary);
        Assert.Equal("Owner-authorized source", PdfInspector.Inspect(result.Pdf).Properties.Title);
        Assert.Contains("Owner-only decryption proof", PdfTextExtractor.ExtractAllText(result.Pdf), StringComparison.Ordinal);
    }

    [Fact]
    public void ReencryptChangesPasswordAlgorithmAndPermissions() {
        byte[] encrypted = PdfDocument.Create(new PdfCreateOptions().Encryption("old-open", "old-owner"))
            .Paragraph(paragraph => paragraph.AddText("Re-encryption proof"))
            .ToBytes();
        var replacement = new PdfStandardEncryptionOptions("new-open") {
            OwnerPassword = "new-owner",
            Algorithm = PdfStandardEncryptionAlgorithm.Aes128,
            AllowedPermissions = PdfStandardPermissions.FillForms
        };

        PdfSecurityMutationResult result = PdfDocument.Load(encrypted, new PdfLoadOptions { Password = "old-owner" }).Reencrypt("old-owner", replacement);
        PdfDocumentInfo userInfo = PdfInspector.Inspect(result.Pdf, new PdfLoadOptions { Password = "new-open" });
        PdfDocumentInfo ownerInfo = PdfInspector.Inspect(result.Pdf, new PdfLoadOptions { Password = "new-owner" });

        Assert.Equal(PdfSecurityMutationKind.Reencrypt, result.Kind);
        Assert.True(result.PreservationReport.IsPreserved, result.PreservationReport.Summary);
        Assert.Equal(4, userInfo.Security.EncryptionRevision);
        Assert.Equal(128, userInfo.Security.EncryptionLengthBits);
        Assert.Equal(PdfStandardPermissions.FillForms, userInfo.Security.AllowedStandardPermissions);
        Assert.Equal(PdfPasswordAuthenticationRole.User, userInfo.Security.PasswordAuthenticationRole);
        Assert.Equal(PdfPasswordAuthenticationRole.Owner, ownerInfo.Security.PasswordAuthenticationRole);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => PdfInspector.Inspect(result.Pdf, new PdfLoadOptions { Password = "old-open" })).Reason);
        Assert.Throws<PdfPermissionDeniedException>(() =>
            PdfTextExtractor.ExtractAllText(result.Pdf, (PdfTextLayoutOptions?)null, new PdfLoadOptions { Password = "new-open" }));
        Assert.Contains(
            "Re-encryption proof",
            PdfTextExtractor.ExtractAllText(result.Pdf, (PdfTextLayoutOptions?)null, new PdfLoadOptions { Password = "new-owner" }),
            StringComparison.Ordinal);
    }

    [Fact]
    public void SecurityRewriteRemainsBlockedForSignedDocuments() {
        byte[] signed = PdfRewritePreservationTestSupport.BuildSignedIncrementalProofPdf();

        PdfMutationPlan plan = PdfMutationPlanner.Plan(signed, PdfMutationOperation.ChangeEncryption);

        Assert.Equal(PdfMutationExecutionMode.Blocked, plan.ExecutionMode);
        Assert.Contains("FullRewrite.SignaturePreservation", plan.BlockerCodes);
    }

    [Fact]
    public void EncryptNormalizesSupportedXrefObjectStreamAndGenerationInputs() {
        byte[][] sources = {
            PdfRewritePreservationTestSupport.BuildSourceStructurePreservationProofPdf(),
            PdfExternalDocumentCompatibilityTests.BuildHybridClassicXrefPdfWithXRefStmAndTrailingStaleDuplicatePage(),
            PdfExternalDocumentCompatibilityTests.BuildIncrementalClassicXrefPdfWithWrongGenerationReplacementPage()
        };

        for (int i = 0; i < sources.Length; i++) {
            PdfSecurityMutationResult result = PdfSecurityEditor.Encrypt(
                sources[i],
                new PdfStandardEncryptionOptions("corpus-open") { OwnerPassword = "corpus-owner" });
            PdfDocumentInfo output = PdfInspector.Inspect(result.Pdf, new PdfLoadOptions { Password = "corpus-open" });

            Assert.True(result.PreservationReport.IsPreserved, "Case " + i + ": " + result.PreservationReport.Summary);
            Assert.True(output.Security.HasEncryption);
            Assert.Equal(result.PreservationReport.Original.PageCount, output.PageCount);
            // Only the hybrid source has a cross-reference stream and a header that allows one. It has no object streams.
            Assert.Equal(i == 1, output.Security.HasXrefStreams);
            Assert.False(output.Security.HasObjectStreams);
            Assert.False(output.Security.HasIncrementalUpdates);
        }
    }

    [Fact]
    public void EncryptAllowsValidatedOutputToGrowBeyondExactSourceInputLimit() {
        byte[] source = PdfRewritePreservationTestSupport.BuildPreservationProofPdf();
        var sourceOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = source.LongLength }
        };

        PdfSecurityMutationResult result = PdfSecurityEditor.Encrypt(
            source,
            new PdfStandardEncryptionOptions("open") { OwnerPassword = "owner" },
            sourceOptions);

        Assert.True(result.Pdf.LongLength > source.LongLength);
        Assert.True(PdfInspector.Inspect(result.Pdf, new PdfLoadOptions { Password = "owner" }).Security.HasEncryption);
    }

    [Fact]
    public void SecurityRewritesPreserveNonPasswordReadOptionsInReturnedDocuments() {
        byte[] source = PdfReaderAndFooterRegressionTests.BuildSingleStreamPdf(
            "/Artifact BMC\n" +
            "BT\n/F1 12 Tf\n72 760 Td\n(Visible artifact header) Tj\nET\n" +
            "EMC\n" +
            "BT\n/F1 12 Tf\n72 720 Td\n(Body text) Tj\nET\n");
        var readOptions = new PdfLoadOptions { IncludeArtifactText = true };
        var firstEncryption = new PdfStandardEncryptionOptions("first-open") { OwnerPassword = "first-owner" };
        var secondEncryption = new PdfStandardEncryptionOptions("second-open") { OwnerPassword = "second-owner" };

        PdfDocument encrypted = PdfDocument.Load(source, readOptions)
            .Encrypt(firstEncryption)
            .ToDocument();
        PdfDocument reencrypted = encrypted
            .Reencrypt("first-owner", secondEncryption)
            .ToDocument();
        PdfDocument decrypted = reencrypted
            .Decrypt("second-owner")
            .ToDocument();

        Assert.Contains("Visible artifact header", encrypted.Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Visible artifact header", reencrypted.Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Visible artifact header", decrypted.Reader.Text(), StringComparison.Ordinal);
        Assert.Contains("Body text", decrypted.Reader.Text(), StringComparison.Ordinal);
    }
}
