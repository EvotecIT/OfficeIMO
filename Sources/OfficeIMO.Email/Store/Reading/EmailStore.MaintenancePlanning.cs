namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    /// <summary>
    /// Produces a read-only, source-bound maintenance plan. Execution remains an explicit second step through the
    /// existing recovery export, PST compaction, or PST split plan APIs and always targets distinct paths.
    /// </summary>
    public EmailStoreMaintenancePlan PlanMaintenance(int maxItems = 100_000,
        CancellationToken cancellationToken = default) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxItems);
        ThrowIfDisposed();
        string fingerprint = GetDurableSourceFingerprint(cancellationToken);
        var validation = Validate(new EmailStoreValidationOptions {
            Mode = EmailStoreValidationMode.Summaries,
            MaxItems = maxItems,
            Scope = new EmailStoreScope { IncludeAssociatedItems = true, IncludeOrphanedItems = true },
            VerifyStructuralIntegrity = true
        }, cancellationToken);
        var recovery = DiscoverRecoverableItems(new EmailStoreRecoveryOptions {
            MaxItemsScanned = maxItems,
            MaxRecoveredItems = maxItems
        }, cancellationToken);
        var recommendations = new List<EmailStoreMaintenanceRecommendation>();
        if (recovery.RecoveredItems.Count > 0) {
            recommendations.Add(new EmailStoreMaintenanceRecommendation(
                EmailStoreMaintenanceAction.RecoveryExport,
                "The bounded source scan found items outside normal folder contents tables.",
                executableByOfficeImo: true, OfficeConversionLossKind.None));
        }
        bool invalid = validation.ItemsFailed > 0 || validation.Diagnostics.Any(item =>
            item.Severity == OfficeDiagnosticSeverity.Error);
        if (invalid && (Format == EmailStoreFormat.Pst || Format == EmailStoreFormat.Ost)) {
            recommendations.Add(new EmailStoreMaintenanceRecommendation(
                EmailStoreMaintenanceAction.VerifiedRewrite,
                "Validation found source defects; plan a distinct-destination PST rewrite and require strict semantic verification.",
                executableByOfficeImo: true, OfficeConversionLossKind.Approximation));
        } else if (invalid) {
            recommendations.Add(new EmailStoreMaintenanceRecommendation(
                EmailStoreMaintenanceAction.ManualIntervention,
                "Validation found defects for a format without a native verified rewrite path.",
                executableByOfficeImo: false, OfficeConversionLossKind.Unassessed));
        }
        bool inspectionIncomplete = validation.WasTruncated
            || validation.StructuralValidationWasTruncated
            || (validation.StructuralIntegrityRequested && !validation.StructuralIntegritySupported)
            || recovery.StoppedAtLimit;
        if (inspectionIncomplete) {
            recommendations.Add(new EmailStoreMaintenanceRecommendation(
                EmailStoreMaintenanceAction.CompleteInspection,
                "One or more item, recovery, structural page, block, or byte bounds stopped inspection before the selected source was fully examined.",
                executableByOfficeImo: true, OfficeConversionLossKind.None));
        }
        if (recommendations.Count == 0) {
            recommendations.Add(new EmailStoreMaintenanceRecommendation(
                EmailStoreMaintenanceAction.None, "The complete selected source contained no defect or orphan signal.",
                executableByOfficeImo: false, OfficeConversionLossKind.None));
        }
        string verifiedFingerprint = GetDurableSourceFingerprint(cancellationToken);
        if (!StringComparer.Ordinal.Equals(fingerprint, verifiedFingerprint)) {
            throw new InvalidOperationException(
                "The email-store source changed while the maintenance plan was being prepared; discard the evidence and plan again against a stable source.");
        }
        return new EmailStoreMaintenancePlan(fingerprint, Format, validation, recovery,
            recommendations.AsReadOnly());
    }
}
