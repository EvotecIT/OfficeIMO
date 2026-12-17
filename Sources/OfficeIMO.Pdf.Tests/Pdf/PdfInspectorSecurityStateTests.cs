using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfInspectorTests {
    [Fact]
    public void UnsignedDocumentHasNoSignatureMarkersOrByteRange() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Unsigned security state."))
            .ToBytes();

        PdfDocumentSecurityInfo rawSecurity = PdfSyntax.ReadDocumentSecurityInfo(pdf, includeParsedDetails: false);
        PdfDocumentSecurityInfo parsedSecurity = PdfReadDocument.Open(pdf).Security;

        Assert.False(rawSecurity.HasSignatures);
        Assert.False(rawSecurity.HasByteRange);
        Assert.False(parsedSecurity.HasSignatures);
        Assert.False(parsedSecurity.HasByteRange);
    }

    [Fact]
    public void RawSecurityNames_RespectPdfNameBoundariesAndCountRepeatedByteRanges() {
        PdfDocumentSecurityInfo markers = PdfSyntax.ReadDocumentSecurityInfo(
            Encoding.ASCII.GetBytes("/ByteRange [0 1] /ByteRange/ID /SigFlags /Sig /XRef /W /ObjStm"),
            includeParsedDetails: false);
        PdfDocumentSecurityInfo prefixes = PdfSyntax.ReadDocumentSecurityInfo(
            Encoding.ASCII.GetBytes("/ByteRangeExtra /SigFlags2 /Sign /XReference /Wider /ObjStm2 /Identifier"),
            includeParsedDetails: false);
        PdfDocumentSecurityInfo terminal = PdfSyntax.ReadDocumentSecurityInfo(
            Encoding.ASCII.GetBytes("/ByteRange"),
            includeParsedDetails: false);

        Assert.True(markers.HasSignatures);
        Assert.True(markers.HasByteRange);
        Assert.Equal(2, markers.SignatureValueCount);
        Assert.True(markers.HasXrefStreams);
        Assert.True(markers.HasObjectStreams);
        Assert.True(markers.HasTrailerId);
        Assert.False(prefixes.HasSignatures);
        Assert.False(prefixes.HasByteRange);
        Assert.Equal(0, prefixes.SignatureValueCount);
        Assert.False(prefixes.HasXrefStreams);
        Assert.False(prefixes.HasObjectStreams);
        Assert.False(prefixes.HasTrailerId);
        Assert.True(terminal.HasByteRange);
        Assert.Equal(1, terminal.SignatureValueCount);
    }

    [Fact]
    public void RawRevisionMarkers_SkipMalformedAndOverflowValuesConsistentlyWithStructuralInspection() {
        byte[] pdf = Encoding.ASCII.GetBytes(
            "%PDF-1.7\nstartxref\n12\nstartxref nope\nstartxref\t2147483648\nstartxref\r\n34\n%%EOF");

        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(pdf, includeParsedDetails: false);
        PdfStructuralMarkerCounts structure = PdfSyntax.InspectStructuralMarkers(pdf, new PdfReadLimits());

        Assert.Equal(new[] { 12, 34 }, security.StartXrefOffsets);
        Assert.Equal(2, structure.StartXrefMarkers);
    }

    [Fact]
    public void Preflight_BlocksEncryptedPdfButReportsSecuritySettings() {
        PdfDocumentPreflight report = PdfInspector.Preflight(BuildEncryptedPdf());

        Assert.False(report.CanRead);
        Assert.False(report.CanRewrite);
        Assert.True(report.Probe.HasEncryption);
        Assert.Null(report.DocumentInfo);
        Assert.True(report.HasSecurityDiagnostics);
        AssertReadBlocker(report, PdfReadBlockerKind.Encryption, "PDF encryption dictionary is missing /O.");
        AssertRewriteBlocker(report, PdfRewriteBlockerKind.Encryption, "Encrypted input requires operation-specific planning. Authenticated unsigned PDFs support proven page, metadata, sanitization, and simple form rewrites when the required permissions are authorized; security changes require owner authorization.");

        PdfDocumentSecurityInfo security = report.Probe.Security;
        Assert.True(security.HasEncryption);
        Assert.True(security.HasReadableEncryptionSettings);
        Assert.Equal(5, security.EncryptObjectNumber);
        Assert.Equal("Standard", security.EncryptionFilter);
        Assert.Equal("adbe.pkcs7.s5", security.EncryptionSubFilter);
        Assert.Equal(2, security.EncryptionVersion);
        Assert.Equal(3, security.EncryptionRevision);
        Assert.Equal(128, security.EncryptionLengthBits);
        Assert.Equal(3900, security.EncryptionPermissions);
        Assert.False(security.EncryptMetadata);
        Assert.True(security.AllowsPrinting);
        Assert.True(security.AllowsModification);
        Assert.True(security.AllowsCopying);
        Assert.True(security.AllowsAnnotationChanges);
        Assert.True(security.AllowsFormFilling);
        Assert.True(security.AllowsAccessibilityExtraction);
        Assert.True(security.AllowsDocumentAssembly);
        Assert.True(security.AllowsHighQualityPrinting);
        Assert.Equal(1, security.RootObjectNumber);
        Assert.Equal(6, security.InfoObjectNumber);
        Assert.True(security.HasTrailerId);
        Assert.Equal(1, security.StartXrefCount);
        Assert.Equal(321, security.LastStartXrefOffset);
        Assert.Equal(new[] { 321 }, security.StartXrefOffsets);
        Assert.Empty(security.PreviousXrefOffsets);
        PdfDocumentRevisionInfo encryptedRevision = Assert.Single(security.Revisions);
        Assert.Equal(1, encryptedRevision.RevisionNumber);
        Assert.Equal(321, encryptedRevision.StartXrefOffset);
        Assert.Null(encryptedRevision.PreviousXrefOffset);
        Assert.False(security.RequiresAppendOnlyMutation);
        Assert.False(report.RequiresAppendOnlyMutation);
        Assert.False(report.CanAppendOnlyMutate);
        Assert.Empty(report.AppendOnlyMutationDiagnostics);
        Assert.Contains("PDF encryption was detected using /Filter /Standard and /SubFilter /adbe.pkcs7.s5 (R=3, 128-bit). No password authorization was established.", report.SecurityDiagnostics);
        Assert.Contains("Raw encryption permissions /P=3900 were detected and are enforced for user-password operations unless the caller explicitly ignores restrictions.", report.SecurityDiagnostics);
        Assert.Contains("PDF encryption was detected using /Filter /Standard and /SubFilter /adbe.pkcs7.s5 (R=3, 128-bit). No password authorization was established.", report.GetCapabilityDiagnostics(PdfPreflightCapability.ExtractText));
        Assert.Contains("Raw encryption permissions /P=3900 were detected and are enforced for user-password operations unless the caller explicitly ignores restrictions.", report.GetCapabilityDiagnostics(PdfPreflightCapability.ManipulatePages));
    }

    [Fact]
    public void PdfDocumentPreflight_ReportsEncryptedInputWithoutOpeningIt() {
        string path = System.IO.Path.GetTempFileName();
        try {
            System.IO.File.WriteAllBytes(path, BuildEncryptedPdf());

            PdfDocumentPreflight report = PdfDocument.Preflight(path);

            Assert.False(report.CanRead);
            Assert.True(report.Probe.HasEncryption);
            Assert.Contains(report.ReadBlockers, blocker => blocker.Kind == PdfReadBlockerKind.Encryption);
        } finally {
            System.IO.File.Delete(path);
        }
    }

    [Fact]
    public void Preflight_DoesNotTreatResourceEncryptNameAsDocumentEncryption() {
        PdfDocumentPreflight report = PdfInspector.Preflight(BuildPdfWithEncryptNamedXObject());

        Assert.True(report.CanRead);
        Assert.True(report.CanRewrite);
        Assert.False(report.Probe.HasEncryption);
        Assert.NotNull(report.DocumentInfo);
        Assert.False(report.DocumentInfo!.Security.HasEncryption);
        Assert.Null(report.DocumentInfo.Security.EncryptObjectNumber);
        Assert.Null(report.DocumentInfo.Security.EncryptionFilter);
        Assert.Empty(report.ReadBlockers);
        Assert.Empty(report.RewriteBlockers);
    }

    [Fact]
    public void Preflight_ExposesAppendOnlyPolicyForUnsignedPdf() {
        byte[] pdf = PdfDocument.Create()
            .WithInfo(title: "Append-only policy")
            .Paragraph(paragraph => paragraph.AddText("Unsigned append-only policy proof."))
            .ToBytes();

        PdfDocumentPreflight report = PdfInspector.Preflight(pdf);
        PdfAppendOnlyMutationReport policy = report.AppendOnlyMutationReport;
        PdfValidationResult validation = PdfValidator.Validate(pdf);

        Assert.True(report.CanRead);
        Assert.True(report.CanRewrite);
        Assert.False(report.RequiresAppendOnlyMutation);
        Assert.False(report.CanAppendOnlyMutate);
        Assert.True(report.CanAppendMetadataRevision);
        Assert.True(report.CanPrepareExternalSignatureRevision);
        Assert.True(policy.CanAppendMetadata);
        Assert.True(policy.CanPrepareExternalSignature);
        Assert.True(policy.CanAppendAnnotations);
        Assert.Contains("Metadata", policy.SupportedActions);
        Assert.Contains("SignaturePrepare", policy.SupportedActions);
        Assert.Contains("Annotations", policy.SupportedActions);
        Assert.Empty(policy.Blockers);
        Assert.Empty(policy.Warnings);
        Assert.Contains("full rewrites may also be possible", policy.Summary, System.StringComparison.Ordinal);
        Assert.Same(policy, report.AppendOnlyMutationReport);
        Assert.True(validation.CanAppendMetadataRevision);
        Assert.True(validation.CanPrepareExternalSignatureRevision);
        Assert.Equal(policy.SupportedActions, validation.AppendOnlyMutationReport.SupportedActions);
    }

    [Fact]
    public void Preservation_RefusesRenumberingASignedSignatureField() {
        byte[] signed = BuildSignedIncrementalPdf();
        // The same document with the signed field as object 15: its signature covers the bytes as numbered.
        byte[] renumbered = System.Text.Encoding.ASCII.GetBytes(System.Text.Encoding.ASCII.GetString(signed)
            .Replace("5 0 obj", "15 0 obj").Replace("[5 0 R]", "[15 0 R]").Replace("/Size 15", "/Size 16"));

        PdfRewritePreservationReport report = PdfRewritePreservation.Assess(signed, renumbered);

        Assert.Equal(new[] { 15 }, report.Rewritten.Security.SignatureFieldObjectNumbers);
        Assert.Contains(report.Issues, issue => issue.Feature == "Security.SignatureFieldObjectNumbers");
    }

    [Fact]
    public void Inspect_ReadsSignatureAndRevisionSecurityState() {
        PdfDocumentInfo info = PdfInspector.Inspect(BuildSignedIncrementalPdf());

        Assert.True(info.HasSecurityState);
        Assert.True(info.HasSignatures);
        PdfDocumentSecurityInfo security = info.Security;
        Assert.False(security.HasEncryption);
        Assert.True(security.HasSignatures);
        Assert.Equal(1, security.SignatureFieldCount);
        Assert.Equal(new[] { 5 }, security.SignatureFieldObjectNumbers);
        Assert.Equal(new[] { "Approval" }, security.SignatureFieldNames);
        Assert.Equal(1, security.SignatureValueCount);
        PdfSignatureInfo signature = Assert.Single(security.Signatures);
        Assert.Equal(1, security.SignatureCount);
        Assert.Equal(6, signature.ObjectNumber);
        Assert.Equal(5, signature.FieldObjectNumber);
        Assert.Equal("Approval", signature.FieldName);
        Assert.True(signature.HasFieldLock);
        Assert.NotNull(signature.FieldLock);
        Assert.Equal("Include", signature.FieldLock.Action);
        Assert.True(signature.FieldLock.LocksIncludedFields);
        Assert.False(signature.FieldLock.LocksAllFields);
        Assert.Equal(new[] { "Total", "Approver" }, signature.FieldLock.Fields);
        Assert.True(signature.HasSeedValue);
        Assert.NotNull(signature.SeedValue);
        Assert.Equal("Adobe.PPKLite", signature.SeedValue.Filter);
        Assert.Equal(new[] { "adbe.pkcs7.detached" }, signature.SeedValue.SubFilters);
        Assert.Equal(new[] { "SHA256", "SHA512" }, signature.SeedValue.DigestMethods);
        Assert.Equal(new[] { "Approval", "Final" }, signature.SeedValue.Reasons);
        Assert.Equal(3, signature.SeedValue.Flags);
        Assert.True(signature.SeedValue.AddRevInfo);
        Assert.Equal(2, signature.SeedValue.MDPPermissionLevel);
        Assert.Equal("Adobe.PPKLite", signature.Filter);
        Assert.Equal("adbe.pkcs7.detached", signature.SubFilter);
        Assert.Equal("Alice", signature.SignerName);
        Assert.Equal("Warsaw", signature.Location);
        Assert.Equal("Approval", signature.Reason);
        Assert.Equal("alice@example.test", signature.ContactInfo);
        Assert.Equal("D:20260607120000+02'00'", signature.SigningTimeRaw);
        Assert.True(signature.HasByteRange);
        Assert.Equal(4, signature.ByteRangeValueCount);
        Assert.Equal(2, signature.ByteRangeSegmentCount);
        Assert.True(signature.HasContents);
        Assert.Equal(3, signature.ContentsSizeBytes);
        Assert.Equal(1, signature.ReferenceCount);
        Assert.True(security.HasByteRange);
        Assert.Equal(4, security.ByteRangeValueCount);
        Assert.Equal(2, security.ByteRangeSegmentCount);
        Assert.Equal(3, security.AcroFormSignatureFlags);
        Assert.True(security.AcroFormSignaturesExist);
        Assert.True(security.AcroFormAppendOnly);
        Assert.True(security.HasDocMdpPermissions);
        Assert.Equal(6, security.DocMdpSignatureObjectNumber);
        Assert.Equal("DocMDP", security.DocMdpTransformMethod);
        Assert.Equal("1.2", security.DocMdpTransformVersion);
        Assert.Equal(2, security.DocMdpPermissionLevel);
        Assert.True(security.HasUsageRights);
        Assert.Equal(new[] { 6 }, security.UsageRightsObjectNumbers);
        Assert.True(security.HasDocumentSecurityStore);
        Assert.True(security.HasLongTermValidationEvidence);
        Assert.Equal(9, security.DocumentSecurityStore.ObjectNumber);
        Assert.Equal(1, security.DocumentSecurityStore.VriEntryCount);
        Assert.Equal(new[] { "ABCDEF" }, security.DocumentSecurityStore.VriKeys);
        Assert.Equal(new[] { 10, 11 }, security.DocumentSecurityStore.CertificateObjectNumbers);
        Assert.Equal(new[] { 12 }, security.DocumentSecurityStore.OcspObjectNumbers);
        Assert.Equal(new[] { 13 }, security.DocumentSecurityStore.CrlObjectNumbers);
        Assert.Equal(new[] { 10 }, security.DocumentSecurityStore.VriCertificateObjectNumbers);
        Assert.Equal(new[] { 12 }, security.DocumentSecurityStore.VriOcspObjectNumbers);
        Assert.Equal(new[] { 13 }, security.DocumentSecurityStore.VriCrlObjectNumbers);
        Assert.Equal(new[] { 14 }, security.DocumentSecurityStore.TimestampObjectNumbers);
        Assert.Equal(4, security.DocumentSecurityStore.TopLevelEvidenceObjectCount);
        Assert.Equal(4, security.DocumentSecurityStore.VriEvidenceObjectCount);
        Assert.Equal(1, security.RootObjectNumber);
        Assert.Equal(8, security.InfoObjectNumber);
        Assert.True(security.HasTrailerId);
        Assert.True(security.HasIncrementalUpdates);
        Assert.True(security.HasPreviousRevision);
        Assert.Equal(2, security.StartXrefCount);
        Assert.Equal(200, security.LastStartXrefOffset);
        Assert.Equal(new[] { 100, 200 }, security.StartXrefOffsets);
        Assert.Equal(new[] { 100 }, security.PreviousXrefOffsets);
        Assert.Equal(2, security.RevisionCount);
        Assert.Equal(1, security.Revisions[0].RevisionNumber);
        Assert.Equal(100, security.Revisions[0].StartXrefOffset);
        Assert.Null(security.Revisions[0].PreviousXrefOffset);
        Assert.Equal(2, security.Revisions[1].RevisionNumber);
        Assert.Equal(200, security.Revisions[1].StartXrefOffset);
        Assert.Equal(100, security.Revisions[1].PreviousXrefOffset);
        Assert.True(security.RequiresAppendOnlyMutation);
        Assert.True(security.BlocksOfficeIMOAppendOnlyMutation);
    }

    [Fact]
    public void Probe_DoesNotReadOutlineItemLinksAsRevisionLinks() {
        byte[] pdf = BuildPdfWithOutline();

        PdfDocumentSecurityInfo security = PdfInspector.Probe(pdf).Security;

        // Outline items carry /Prev and /Next references; only a trailer's /Prev links revisions.
        Assert.Empty(security.PreviousXrefOffsets);
        Assert.Equal(1, security.RevisionCount);
        Assert.Null(Assert.Single(security.Revisions).PreviousXrefOffset);
        Assert.False(security.HasIncrementalUpdates);
    }

    [Fact]
    public void AppendOnlyAnnotation_OnADocumentWithAnOutline_ExtendsItsRevisionChain() {
        byte[] pdf = BuildPdfWithOutline();

        PdfAnnotationEditResult result = PdfDocument.Load(pdf).Annotations.Add(new PdfAnnotationCreateOptions {
            PageNumber = 1,
            Subtype = "Square",
            Rectangle = new[] { 50D, 50D, 90D, 90D },
            ExecutionPreference = PdfMutationExecutionPreference.RequireAppendOnly
        });

        PdfDocumentSecurityInfo security = PdfInspector.Probe(result.Bytes).Security;
        Assert.Equal(2, security.RevisionCount);
        Assert.Equal(security.Revisions[0].StartXrefOffset, security.Revisions[1].PreviousXrefOffset);
        Assert.Single(PdfDocument.Load(result.Bytes).Annotations.GetForEditing());
    }

    private static byte[] BuildPdfWithOutline() {
        var objects = new[] {
            "<< /Type /Catalog /Pages 2 0 R /Outlines 4 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 400] /Resources << >> >>",
            "<< /Type /Outlines /First 5 0 R /Last 7 0 R /Count 3 >>",
            "<< /Title (One) /Parent 4 0 R /Next 6 0 R /Dest [3 0 R /Fit] >>",
            "<< /Title (Two) /Parent 4 0 R /Prev 5 0 R /Next 7 0 R /Dest [3 0 R /Fit] >>",
            "<< /Title (Three) /Parent 4 0 R /Prev 6 0 R /Dest [3 0 R /Fit] >>"
        };
        var builder = new System.Text.StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Length; index++) {
            offsets.Add(builder.Length);
            builder.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = builder.Length;
        builder.Append("xref\n0 ").Append(objects.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) builder.Append(offset.ToString("D10")).Append(" 00000 n \n");
        builder.Append("trailer\n<< /Size ").Append(objects.Length + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return System.Text.Encoding.ASCII.GetBytes(builder.ToString());
    }

    [Fact]
    public void Preflight_ReportsSignatureAndRevisionSecurityDiagnostics() {
        byte[] pdf = BuildSignedIncrementalPdf();
        PdfDocumentPreflight report = PdfInspector.Preflight(pdf);

        Assert.True(report.CanRead);
        Assert.False(report.CanRewrite);
        Assert.True(report.RequiresAppendOnlyMutation);
        Assert.False(report.CanAppendOnlyMutate);
        Assert.False(report.CanAppendMetadataRevision);
        Assert.False(report.CanAppendFormFieldRevision);
        Assert.False(report.CanPrepareExternalSignatureRevision);
        Assert.False(report.Can(PdfPreflightCapability.AppendMetadataRevision));
        Assert.False(report.Can(PdfPreflightCapability.AppendFormFieldRevision));
        Assert.False(report.Can(PdfPreflightCapability.PrepareExternalSignatureRevision));
        Assert.True(report.HasSecurityDiagnostics);
        Assert.Contains("PDF signature markers were detected in 1 signature field (Approval); rewrite would invalidate signatures unless append-only signature preservation is implemented.", report.SecurityDiagnostics);
        Assert.Contains("Signature /ByteRange markers were detected with 2 segments.", report.SecurityDiagnostics);
        Assert.Contains("AcroForm /SigFlags indicates append-only updates are expected.", report.SecurityDiagnostics);
        Assert.Contains("Catalog /Perms contains DocMDP permissions; rewrite requires certification-signature preservation semantics.", report.SecurityDiagnostics);
        Assert.Contains("DocMDP certification permission level /P=2 was detected.", report.SecurityDiagnostics);
        Assert.Contains("Catalog /Perms contains usage-rights entries; rewrite may invalidate viewer-extended rights.", report.SecurityDiagnostics);
        Assert.Contains("Document Security Store (/DSS) was detected with 1 VRI entry; signature validation evidence must be preserved during mutation.", report.SecurityDiagnostics);
        Assert.Contains("Incremental update markers were detected (2 startxref sections); safe mutation requires append-only revision preservation.", report.SecurityDiagnostics);
        Assert.Contains("Usage-rights entries must be preserved before append-only mutation.", report.AppendOnlyMutationDiagnostics);

        PdfAppendOnlyMutationReport policy = report.AppendOnlyMutationReport;
        Assert.False(policy.CanAppendAny);
        Assert.False(policy.CanAppendMetadata);
        Assert.False(policy.CanAppendFormFields);
        Assert.False(policy.CanPrepareExternalSignature);
        Assert.True(policy.BlocksAllAppendOnlyMutation);
        Assert.Contains("Metadata", policy.BlockedActions);
        Assert.Contains("FormFill", policy.BlockedActions);
        Assert.Contains("SignaturePrepare", policy.BlockedActions);
        Assert.Contains("Attachments", policy.BlockedActions);
        Assert.Contains("UsageRights", policy.Blockers);
        Assert.Contains("Signed", policy.Blockers);
        Assert.Contains("DocMDPAllowsFormFill", policy.Warnings);
        Assert.Contains("SignedDocMDPFormFill", policy.Warnings);
        Assert.Contains("ExistingIncrementalRevisions", policy.Warnings);
        Assert.Contains("acro-form-append-only", policy.Warnings);
        Assert.Contains("Append-only mutation is blocked for this input", policy.Summary, System.StringComparison.Ordinal);

        PdfAppendOnlyMutationReport directPolicy = PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(report.Probe.Security);
        Assert.Equal(policy.SupportedActions, directPolicy.SupportedActions);
        Assert.Equal(policy.BlockedActions, directPolicy.BlockedActions);
        Assert.Equal(policy.Blockers, directPolicy.Blockers);
        Assert.Equal(policy.Warnings, directPolicy.Warnings);

        IReadOnlyList<string> appendMetadataDiagnostics = report.GetCapabilityDiagnostics(PdfPreflightCapability.AppendMetadataRevision);
        Assert.Contains("PDF append-only metadata revision is not available for this PDF.", appendMetadataDiagnostics);
        Assert.Contains("Append-only blocker: UsageRights.", appendMetadataDiagnostics);
        Assert.Contains("Append-only blocker: Signed.", appendMetadataDiagnostics);
        Assert.Contains("Append-only warning: ExistingIncrementalRevisions.", appendMetadataDiagnostics);

        IReadOnlyList<string> appendSignatureDiagnostics = report.GetCapabilityDiagnostics(PdfPreflightCapability.PrepareExternalSignatureRevision);
        Assert.Contains("PDF append-only external-signature preparation is not available for this PDF.", appendSignatureDiagnostics);
        Assert.Contains("Append-only blocker: UsageRights.", appendSignatureDiagnostics);
        Assert.Contains("Append-only warning: acro-form-append-only.", appendSignatureDiagnostics);

        PdfValidationResult validation = PdfValidator.Validate(pdf);
        Assert.False(validation.CanAppendMetadataRevision);
        Assert.False(validation.CanAppendFormFieldRevision);
        Assert.False(validation.CanPrepareExternalSignatureRevision);
        Assert.False(validation.Can(PdfPreflightCapability.AppendMetadataRevision));
        Assert.False(validation.Can(PdfPreflightCapability.AppendFormFieldRevision));
        Assert.False(validation.Can(PdfPreflightCapability.PrepareExternalSignatureRevision));
        Assert.Equal(policy.Blockers, validation.AppendOnlyMutationReport.Blockers);

        IReadOnlyList<string> pageDiagnostics = report.GetCapabilityDiagnostics(PdfPreflightCapability.ManipulatePages);
        Assert.Contains("Signed PDF files are not supported for rewriting by OfficeIMO.Pdf yet.", pageDiagnostics);
        Assert.Contains("PDF signature markers were detected in 1 signature field (Approval); rewrite would invalidate signatures unless append-only signature preservation is implemented.", pageDiagnostics);
        Assert.Contains("Incremental update markers were detected (2 startxref sections); safe mutation requires append-only revision preservation.", pageDiagnostics);

        IReadOnlyList<string> formDiagnostics = report.GetCapabilityDiagnostics(PdfPreflightCapability.FillSimpleFormFields);
        Assert.Contains("Signed PDF files are not supported for form filling or flattening by OfficeIMO.Pdf yet.", formDiagnostics);
        Assert.Contains("PDF signature markers were detected in 1 signature field (Approval); rewrite would invalidate signatures unless append-only signature preservation is implemented.", formDiagnostics);
        Assert.Contains("Signature /ByteRange markers were detected with 2 segments.", formDiagnostics);
    }

    [Fact]
    public void LogicalDocument_Load_ReadsSignatureAndRevisionSecurityState() {
        PdfDocumentInfo documentInfo = PdfDocument.Load(BuildSignedIncrementalPdf()).Inspect();

        Assert.True(documentInfo.HasSecurityState);
        Assert.True(documentInfo.Security.HasSignatures);
        Assert.True(documentInfo.Security.HasIncrementalUpdates);
        Assert.True(documentInfo.Security.RequiresAppendOnlyMutation);
        Assert.Equal(new[] { "Approval" }, documentInfo.Security.SignatureFieldNames);
        Assert.Equal(new[] { 100, 200 }, documentInfo.Security.StartXrefOffsets);
        Assert.Equal(new[] { 100 }, documentInfo.Security.PreviousXrefOffsets);
        Assert.Equal(2, documentInfo.Security.ByteRangeSegmentCount);
        PdfSignatureInfo signature = Assert.Single(documentInfo.Security.Signatures);
        Assert.Equal("Alice", signature.SignerName);
        Assert.Equal(new[] { "Total", "Approver" }, signature.FieldLock?.Fields);
        Assert.Equal(new[] { "SHA256", "SHA512" }, signature.SeedValue?.DigestMethods);
        Assert.True(documentInfo.Security.HasLongTermValidationEvidence);
        Assert.Equal(new[] { "ABCDEF" }, documentInfo.Security.DocumentSecurityStore.VriKeys);
        Assert.Equal(new[] { 14 }, documentInfo.Security.DocumentSecurityStore.TimestampObjectNumbers);
        Assert.Equal("DocMDP", documentInfo.Security.DocMdpTransformMethod);
        Assert.Equal(2, documentInfo.Security.DocMdpPermissionLevel);
    }

    private static byte[] BuildEncryptedPdf() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R >>",
            "endobj",
            "4 0 obj",
            "<< /Length 0 >>",
            "stream",
            "",
            "endstream",
            "endobj",
            "5 0 obj",
            "<< /Filter /Standard /SubFilter /adbe.pkcs7.s5 /V 2 /R 3 /Length 128 /P 3900 /EncryptMetadata false >>",
            "endobj",
            "6 0 obj",
            "<< /Producer (OfficeIMO security fixture) >>",
            "endobj",
            "trailer",
            "<< /Root 1 0 R /Info 6 0 R /Encrypt 5 0 R /ID [(abc) (def)] /Size 7 >>",
            "startxref",
            "321",
            "%%EOF"
        });

        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildPdfWithEncryptNamedXObject() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /Encrypt 5 0 R >> >> /Contents 4 0 R >>",
            "endobj",
            "4 0 obj",
            "<< /Length 15 >>",
            "stream",
            "q /Encrypt Do Q",
            "endstream",
            "endobj",
            "5 0 obj",
            "<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Length 0 >>",
            "stream",
            "",
            "endstream",
            "endobj",
            "trailer",
            "<< /Root 1 0 R /Size 6 >>",
            "startxref",
            "123",
            "%%EOF"
        });

        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildSignedIncrementalPdf() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R /AcroForm 7 0 R /Perms << /DocMDP 6 0 R /UR3 6 0 R >> /DSS 9 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R /Annots [5 0 R] >>",
            "endobj",
            "4 0 obj",
            "<< /Length 0 >>",
            "stream",
            "",
            "endstream",
            "endobj",
            "5 0 obj",
            "<< /FT /Sig /T (Approval) /V 6 0 R /Subtype /Widget /Rect [10 10 120 40] /Lock << /Type /SigFieldLock /Action /Include /Fields [(Total) (Approver)] >> /SV << /Filter /Adobe.PPKLite /SubFilter [/adbe.pkcs7.detached] /DigestMethod [/SHA256 /SHA512] /Reasons [(Approval) (Final)] /Ff 3 /AddRevInfo true /MDP << /P 2 >> >> >>",
            "endobj",
            "6 0 obj",
            "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Alice) /Location (Warsaw) /Reason (Approval) /ContactInfo (alice@example.test) /M (D:20260607120000+02'00') /ByteRange [0 10 20 30] /Contents <001122> /Reference [<< /TransformMethod /DocMDP /TransformParams << /Type /TransformParams /V /1.2 /P 2 >> >>] >>",
            "endobj",
            "7 0 obj",
            "<< /Fields [5 0 R] /SigFlags 3 >>",
            "endobj",
            "8 0 obj",
            "<< /Producer (OfficeIMO signed fixture) >>",
            "endobj",
            "9 0 obj",
            "<< /Certs [10 0 R 11 0 R] /OCSPs [12 0 R] /CRLs [13 0 R] /VRI << /ABCDEF << /Cert [10 0 R] /OCSP [12 0 R] /CRL [13 0 R] /TS 14 0 R >> >> >>",
            "endobj",
            "10 0 obj",
            "<< /Type /EmbeddedFile /Length 0 >>",
            "endobj",
            "11 0 obj",
            "<< /Type /EmbeddedFile /Length 0 >>",
            "endobj",
            "12 0 obj",
            "<< /Type /EmbeddedFile /Length 0 >>",
            "endobj",
            "13 0 obj",
            "<< /Type /EmbeddedFile /Length 0 >>",
            "endobj",
            "14 0 obj",
            "<< /Type /TimestampEvidence /Length 0 >>",
            "endobj",
            "trailer",
            "<< /Root 1 0 R /Info 8 0 R /ID [(abc) (def)] /Size 15 /Prev 100 >>",
            "startxref",
            "100",
            "%%EOF",
            "startxref",
            "200",
            "%%EOF"
        });

        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }
}

public partial class PdfInspectorTests {
    [Fact]
    public void ParsedSecurity_ResolvesRootAndInfoFromSourceWhenTrailerOmitsThem() {
        // No trailer names /Root or /Info. The only references are in an object body, which the source pass reads.
        var builder = new StringBuilder("%PDF-1.7\n");
        var offsets = new int[4];
        void AddObject(int number, string body) {
            offsets[number] = builder.Length;
            builder.Append(number).Append(" 0 obj\n").Append(body).Append("\nendobj\n");
        }

        AddObject(1, "<< /Type /Catalog /Pages 2 0 R >>");
        AddObject(2, "<< /Type /Pages /Kids [] /Count 0 >>");
        AddObject(3, "<< /Root 1 0 R /Info 3 0 R >>");
        int xref = builder.Length;
        builder.Append("xref\n0 4\n0000000000 65535 f \n");
        for (int number = 1; number <= 3; number++) builder.Append(offsets[number].ToString("D10")).Append(" 00000 n \n");
        builder.Append("trailer\n<< /Size 4 >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        byte[] pdf = Encoding.ASCII.GetBytes(builder.ToString());

        PdfDocumentSecurityInfo security = PdfReadDocument.Open(pdf).Security;

        Assert.Equal(1, security.RootObjectNumber);
        Assert.Equal(0, security.RootObjectGeneration);
        Assert.Equal(3, security.InfoObjectNumber);
        Assert.Equal(0, security.InfoObjectGeneration);
    }
}
