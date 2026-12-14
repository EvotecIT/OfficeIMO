namespace OfficeIMO.Access {
    /// <summary>Disposition of a single operation for the assessed model and target.</summary>
    public enum AccessOperationStatus {
        /// <summary>The operation has qualified support.</summary>
        Supported,
        /// <summary>A codec or required qualification is unavailable.</summary>
        Unsupported
    }

    /// <summary>Creates shared diagnostics for Access findings. Location holds the identity of the model object, never its name or content.</summary>
    internal static class AccessDiagnostics {
        internal const string Format = "Access";

        internal static OfficeDiagnostic Create(string code, string message, Guid? objectId = null,
            OfficeConversionLossKind lossKind = OfficeConversionLossKind.None) =>
            new OfficeDiagnostic(code, lossKind == OfficeConversionLossKind.None
                ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning, message, objectId?.ToString(), Format, lossKind);

        /// <summary>A finding that stops the requested operation.</summary>
        internal static OfficeDiagnostic Blocker(string code, string message, Guid? objectId = null,
            OfficeConversionLossKind lossKind = OfficeConversionLossKind.None) =>
            new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Error, message, objectId?.ToString(), Format, lossKind);

        internal static OfficeDiagnostic Relocate(OfficeDiagnostic item, Guid objectId) =>
            new OfficeDiagnostic(item.Code, item.Severity, item.Message, objectId.ToString(), Format, item.LossKind);
    }

    /// <summary>Immutable save assessment bound to one document revision.</summary>
    public sealed class AccessOperationReport {
        internal AccessOperationReport(Guid documentId, long revision, AccessFileFormat target, AccessFormatProfile profile, IReadOnlyList<OfficeDiagnostic> diagnostics, AccessOperationStatus status = AccessOperationStatus.Unsupported) {
            DocumentId = documentId; Revision = revision; TargetFormat = target; TargetProfile = profile; Diagnostics = diagnostics; Status = status;
        }
        /// <summary>Identity of the assessed document.</summary>
        public Guid DocumentId { get; }
        /// <summary>Revision assessed before output.</summary>
        public long Revision { get; }
        /// <summary>Selected output family.</summary>
        public AccessFileFormat TargetFormat { get; }
        /// <summary>Selected physical output generation.</summary>
        public AccessFormatProfile TargetProfile { get; }
        /// <summary>Support for this operation; lack of a writer is never classified as loss-free success.</summary>
        public AccessOperationStatus Status { get; }
        /// <summary>Whether the requested mapping would lose information.</summary>
        public bool HasLoss => Diagnostics.Any(item => item.LossKind != OfficeConversionLossKind.None);
        /// <summary>Reasons and qualification gaps.</summary>
        public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }
        /// <summary>Rejects a report from another document or a stale revision.</summary>
        public void RequireCurrent(AccessDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            document.EnsureNotDisposed();
            if (document.Id != DocumentId || document.Revision != Revision || document.HasActiveUpdate) throw new InvalidOperationException("The Access assessment is stale or belongs to another document. Assess again after committing edits.");
        }
        /// <summary>Requires a supported operation without known loss. Unsupported codecs fail before output.</summary>
        public void ThrowIfLoss() {
            if (Status != AccessOperationStatus.Supported || HasLoss) throw new AccessOperationNotSupportedException(this);
        }
    }

    /// <summary>An unavailable native operation with its machine-readable assessment.</summary>
    public sealed class AccessOperationNotSupportedException : NotSupportedException {
        internal AccessOperationNotSupportedException(AccessOperationReport report) : base(string.Join(" ", report.Diagnostics.Select(d => d.Message))) { Report = report; }
        /// <summary>The assessment that prevented output.</summary>
        public AccessOperationReport Report { get; }
    }
}
