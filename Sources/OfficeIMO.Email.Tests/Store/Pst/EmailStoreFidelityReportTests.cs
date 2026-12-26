using OfficeIMO.Email.Store;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailStoreFidelityReportTests {
    [Fact]
    public void StoreFormatExportReportsImplementCommonTypedFidelityContract() {
        var reference = new EmailStoreItemReference("item-1", "folder-1", false, false);
        var skipped = EmailDiagnostic.ForStore("EMAIL_STORE_TEST_EXPORT_SKIPPED", "The selected source item was not exported.",
            OfficeDiagnosticSeverity.Warning, "item/item-1", OfficeConversionLossKind.Omission, operation: "export");
        var note = EmailDiagnostic.ForStore("EMAIL_STORE_TEST_NOTE", "The selected source item has a note.",
            OfficeDiagnosticSeverity.Information, "item/item-1");
        var failedEntry = new EmailStoreExportEntry(reference, null, 0, new[] { skipped, note });
        var directory = new EmailStoreExportReport(
            "export", true, manifestPath: null, new[] { failedEntry }, Array.Empty<EmailDiagnostic>());
        var mbox = new EmailStoreExportReport(
            "export.mbox", true, null, Array.Empty<EmailStoreExportEntry>(), Array.Empty<EmailDiagnostic>(), isMbox: true);
        var discovery = new EmailStoreRecoveryReport(
            itemsScanned: 1,
            stoppedAtLimit: true,
            recoveredItems: Array.Empty<EmailStoreItemReference>(),
            diagnostics: Array.Empty<EmailDiagnostic>());
        var recovery = new EmailStoreRecoveryExportReport(
            "recovery", discovery, manifestPath: null,
            entries: Array.Empty<EmailStoreExportEntry>(),
            diagnostics: Array.Empty<EmailDiagnostic>());

        OfficeConversionReport[] reports = { directory, mbox, recovery };
        IReadOnlyList<OfficeDiagnostic> flattened =
            OfficeConversionFidelityDiagnostics.Flatten(reports);

        AssertSameFindings(directory, directory.NativeDiagnostics);
        AssertSameFindings(mbox, mbox.NativeDiagnostics);
        AssertSameFindings(recovery, recovery.NativeDiagnostics);
        var warning = new EmailDiagnostic("EMAIL_TEST_WARNING", "The message has an odd header.", OfficeDiagnosticSeverity.Warning, "headers");
        var message = new EmailConversionReport(EmailFileFormat.Eml, EmailFileFormat.OutlookMsg, new[] { skipped, note, warning });
        AssertSameFindings(message, message.NativeDiagnostics);
        Assert.All(reports, report => {
            Assert.True(report.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
        });
        Assert.Contains(flattened, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_TEST_EXPORT_SKIPPED" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(flattened, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_EXPORT_SELECTION_TRUNCATED" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(flattened, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_EXPORT_ITEMS_OMITTED" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(flattened, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_MBOX_SELECTION_TRUNCATED" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(flattened, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_RECOVERY_DISCOVERY_TRUNCATED" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void SuccessfulStoreFormatExportReportsPassStrictAcceptance() {
        var directory = new EmailStoreExportReport(
            "export", false, manifestPath: null,
            entries: Array.Empty<EmailStoreExportEntry>(),
            diagnostics: Array.Empty<EmailDiagnostic>());
        var mbox = new EmailStoreExportReport(
            "export.mbox", false, null,
            entries: Array.Empty<EmailStoreExportEntry>(),
            diagnostics: Array.Empty<EmailDiagnostic>(), isMbox: true);
        var discovery = new EmailStoreRecoveryReport(
            itemsScanned: 0,
            stoppedAtLimit: false,
            recoveredItems: Array.Empty<EmailStoreItemReference>(),
            diagnostics: Array.Empty<EmailDiagnostic>());
        var recovery = new EmailStoreRecoveryExportReport(
            "recovery", discovery, manifestPath: null,
            entries: Array.Empty<EmailStoreExportEntry>(),
            diagnostics: Array.Empty<EmailDiagnostic>());

        foreach (OfficeConversionReport report in new OfficeConversionReport[] { directory, mbox, recovery }) {
            Assert.False(report.HasLoss);
            Assert.Empty(report.Diagnostics);
            report.ThrowIfLoss();
        }
    }

    [Fact]
    public void StoreWriteReport_ClassifiesContinuedAttachmentLossAsOmission() {
        var omitted = EmailDiagnostic.ForStore("EMAIL_STORE_PST_WRITE_ATTACHMENT_CONTENT_UNAVAILABLE",
            "Attachment content was unavailable and only metadata was written.", OfficeDiagnosticSeverity.Error, "attachment/0x00000001",
            OfficeConversionLossKind.Omission, operation: "write");
        var report = new EmailStorePstWriteReport(
            "destination.pst", 1, 1, 128, new[] { omitted });

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics);

        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.True(report.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
    }

    [Fact]
    public void StoreWriteReportPreservesOmissionAndFailureCategories() {
        var skipped = EmailDiagnostic.ForStore("EMAIL_STORE_TEST_SKIPPED", "One source item was skipped.", OfficeDiagnosticSeverity.Warning,
            "folder/item", OfficeConversionLossKind.Omission, operation: "write");
        var failed = EmailDiagnostic.ForStore(
            "EMAIL_STORE_TEST_FAILED",
            "The destination could not preserve the item.",
            OfficeDiagnosticSeverity.Error,
            "folder/item");
        var report = new EmailStorePstWriteReport(
            "destination.pst", 1, 0, 0, new[] { skipped, failed });

        OfficeConversionReport common = report;

        Assert.True(report.HasLoss);
        Assert.True(common.HasLoss);
        Assert.Equal(OfficeConversionLossKind.Omission,
            Assert.Single(common.Diagnostics,
                diagnostic => diagnostic.Code == "EMAIL_STORE_TEST_SKIPPED").LossKind);
        Assert.Equal(OfficeConversionLossKind.Failure,
            Assert.Single(common.Diagnostics,
                diagnostic => diagnostic.Code == "EMAIL_STORE_TEST_FAILED").LossKind);
        Assert.ThrowsAny<OfficeConversionException>(common.ThrowIfLoss);
    }

    [Fact]
    public void PstWriterDiagnosticTruncationFailsClosedAcrossComposedReports() {
        var retained = EmailDiagnostic.ForStore(
            "EMAIL_STORE_TEST_INFORMATION",
            "One informational writer diagnostic was retained.",
            OfficeDiagnosticSeverity.Information,
            "destination.pst");
        var write = new EmailStorePstWriteReport(
            "destination.pst", 1, 1, 128, new[] { retained }, diagnosticsTruncated: true);
        var sourceIdentity = new EmailStoreSourceIdentity(
            EmailStoreFormat.Pst, 128, "catalog", "durable");
        var verification = new EmailStorePstVerificationReport(
            attemptedItems: 1,
            matchedItems: 1,
            mismatchedItems: 0,
            failedItems: 0,
            issues: Array.Empty<EmailStorePstVerificationIssue>(),
            issuesTruncated: false,
            manifestPath: null);
        var conversion = new EmailStorePstExportReport(
            EmailStoreFormat.Pst,
            write,
            sourceFolders: 1,
            convertedItems: 1,
            skippedItems: 0,
            verification,
            diagnostics: new[] { retained },
            sourceIdentity,
            wasResumed: false);
        var mutationPlan = new EmailStorePstMutationPlan(
            "source.pst",
            Array.Empty<EmailStorePstMutationPlanOperation>(),
            resultingFolderCount: 1,
            resultingItemCount: 1,
            estimatedRewriteBytes: 128,
            diagnostics: Array.Empty<EmailDiagnostic>());
        var mutation = new EmailStorePstMutationReport(
            "source.pst",
            backupPath: null,
            mutationPlan,
            write,
            verification: null,
            createdFolders: 0,
            renamedFolders: 0,
            movedFolders: 0,
            deletedFolders: 0,
            addedItems: 0,
            copiedItems: 0,
            replacedItems: 0,
            patchedItems: 0,
            movedItems: 0,
            deletedItems: 0,
            folderIdMap: new Dictionary<EmailStoreFolderId, EmailStoreFolderId>(),
            itemIdMap: new Dictionary<EmailStoreItemId, EmailStoreItemId>(),
            operationResults: Array.Empty<EmailStorePstMutationOperationResult>(),
            diagnostics: new[] { retained });
        var splitPlan = new EmailStorePstSplitPlanPart(
            number: 1,
            destinationPath: "destination.part001.pst",
            items: Array.Empty<EmailStoreItemReference>(),
            estimatedBytes: 128,
            estimatedTargetBytes: 256,
            containsOversizedItem: false);
        var split = new EmailStorePstSplitPartReport(
            splitPlan, write, verification, skippedItems: 0, diagnostics: new[] { retained });
        var merge = new EmailStorePstMergeReport(
            write,
            sources: Array.Empty<EmailStoreMergeSourceReport>(),
            inspectedItems: 1,
            writtenItems: 1,
            duplicateItems: 0,
            skippedItems: 0,
            retryCount: 0,
            diagnostics: new[] { retained },
            diagnosticsTruncated: true);

        AssertSameFindings(write, write.NativeDiagnostics);
        AssertSameFindings(conversion, conversion.NativeDiagnostics);
        AssertSameFindings(mutation, mutation.NativeDiagnostics);
        AssertSameFindings(split, split.NativeDiagnostics);
        AssertSameFindings(merge, merge.NativeDiagnostics);
        foreach (OfficeConversionReport report in new OfficeConversionReport[] {
            write, conversion, mutation, split, merge
        }) {
            OfficeDiagnostic diagnostic = Assert.Single(
                report.Diagnostics,
                item => item.Code == "EMAIL_STORE_PST_WRITE_DIAGNOSTICS_TRUNCATED");
            Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
            Assert.Equal("destination.pst", diagnostic.Location);
            Assert.True(report.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
        }
    }

    [Fact]
    public void StoreConversionReportClassifiesSkippedItemsWithoutAggregateOnlyLoss() {
        var write = new EmailStorePstWriteReport(
            "destination.pst", 1, 1, 128, Array.Empty<EmailDiagnostic>());
        var identity = new EmailStoreSourceIdentity(
            EmailStoreFormat.Pst, 128, "catalog", "durable");
        var report = new EmailStorePstExportReport(
            EmailStoreFormat.Pst,
            write,
            sourceFolders: 1,
            convertedItems: 1,
            skippedItems: 1,
            verification: null,
            diagnostics: Array.Empty<EmailDiagnostic>(),
            sourceIdentity: identity,
            wasResumed: false);

        OfficeConversionReport common = report;
        OfficeDiagnostic diagnostic = Assert.Single(common.Diagnostics);

        Assert.True(report.HasLoss);
        Assert.True(report.HasLoss);
        Assert.Equal("EMAIL_STORE_ITEMS_SKIPPED", diagnostic.Code);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.ThrowsAny<OfficeConversionException>(common.ThrowIfLoss);
    }

    [Fact]
    public void StoreComposedReportsFailClosedOnVerificationMismatch() {
        var write = new EmailStorePstWriteReport(
            "destination.pst", 1, 1, 128, Array.Empty<EmailDiagnostic>());
        var sourceIdentity = new EmailStoreSourceIdentity(
            EmailStoreFormat.Pst, 128, "catalog", "durable");
        var failedVerification = new EmailStorePstVerificationReport(
            attemptedItems: 1,
            matchedItems: 0,
            mismatchedItems: 1,
            failedItems: 0,
            issues: Array.Empty<EmailStorePstVerificationIssue>(),
            issuesTruncated: false,
            manifestPath: null);
        var conversion = new EmailStorePstExportReport(
            EmailStoreFormat.Pst,
            write,
            sourceFolders: 1,
            convertedItems: 1,
            skippedItems: 0,
            verification: failedVerification,
            diagnostics: Array.Empty<EmailDiagnostic>(),
            sourceIdentity,
            wasResumed: false);
        var mutationPlan = new EmailStorePstMutationPlan(
            "source.pst",
            Array.Empty<EmailStorePstMutationPlanOperation>(),
            resultingFolderCount: 1,
            resultingItemCount: 1,
            estimatedRewriteBytes: 128,
            diagnostics: Array.Empty<EmailDiagnostic>());
        var mutationVerification = new EmailStorePstVerificationReport(
            attemptedFolders: 1,
            matchedFolders: 0,
            mismatchedFolders: 1,
            failedFolders: 0,
            unexpectedFolders: 0,
            attemptedItems: 1,
            matchedItems: 0,
            mismatchedItems: 1,
            failedItems: 0,
            issues: Array.Empty<EmailStorePstVerificationIssue>(),
            issuesTruncated: false,
            manifestPath: null);
        var mutation = new EmailStorePstMutationReport(
            "source.pst",
            backupPath: null,
            mutationPlan,
            write,
            mutationVerification,
            createdFolders: 0,
            renamedFolders: 0,
            movedFolders: 0,
            deletedFolders: 0,
            addedItems: 0,
            copiedItems: 0,
            replacedItems: 0,
            patchedItems: 0,
            movedItems: 0,
            deletedItems: 0,
            folderIdMap: new Dictionary<EmailStoreFolderId, EmailStoreFolderId>(),
            itemIdMap: new Dictionary<EmailStoreItemId, EmailStoreItemId>(),
            operationResults: Array.Empty<EmailStorePstMutationOperationResult>(),
            diagnostics: Array.Empty<EmailDiagnostic>());

        AssertSameFindings(conversion, conversion.NativeDiagnostics);
        AssertSameFindings(mutation, mutation.NativeDiagnostics);
        foreach (OfficeConversionReport report in new OfficeConversionReport[] { conversion, mutation }) {
            Assert.True(report.HasLoss);
            Assert.Contains(report.Diagnostics,
                diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
            Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
        }
    }

    // Both lists tell the same story, so the typed one alone explains HasLoss.
    private static void AssertSameFindings(OfficeConversionReport report, IReadOnlyList<EmailDiagnostic> native) {
        Assert.Equal(report.Diagnostics.Select(static finding => (finding.Code, finding.Location, finding.LossKind, finding.Severity)),
            native.Select(static finding => (finding.Code, finding.Location, finding.LossKind, finding.Severity)));
        Assert.Equal(report.HasLoss, native.Any(static finding => finding.LossKind != OfficeConversionLossKind.None));
    }
}
