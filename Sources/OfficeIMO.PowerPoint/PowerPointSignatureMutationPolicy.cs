using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Security;

namespace OfficeIMO.PowerPoint {
    /// <summary>Action taken by the latest signature mutation check.</summary>
    public enum PowerPointSignatureMutationAction {
        /// <summary>No signature metadata was present.</summary>
        None,
        /// <summary>Save was blocked.</summary>
        Blocked,
        /// <summary>Signature metadata was removed.</summary>
        Removed,
        /// <summary>Signature metadata was preserved by explicit policy.</summary>
        Preserved
    }

    /// <summary>Structured signature inspection and mutation-policy evidence.</summary>
    public sealed class PowerPointSignatureReport {
        internal PowerPointSignatureReport(bool hasOriginPart, int xmlSignaturePartCount,
            bool hasApplicationSignatureFlag, bool hasLegacyBinarySignatureStream,
            bool hasLegacyXmlSignatureStorage, OfficeSignatureMutationPolicy policy,
            PowerPointSignatureMutationAction action) {
            HasOriginPart = hasOriginPart;
            XmlSignaturePartCount = xmlSignaturePartCount;
            HasApplicationSignatureFlag = hasApplicationSignatureFlag;
            HasLegacyBinarySignatureStream = hasLegacyBinarySignatureStream;
            HasLegacyXmlSignatureStorage = hasLegacyXmlSignatureStorage;
            Policy = policy;
            Action = action;
        }

        /// <summary>Whether the package contains a digital-signature origin part.</summary>
        public bool HasOriginPart { get; }
        /// <summary>Number of XML signature parts.</summary>
        public int XmlSignaturePartCount { get; }
        /// <summary>Whether extended application properties advertise a digital signature.</summary>
        public bool HasApplicationSignatureFlag { get; }
        /// <summary>Whether a binary PowerPoint package contains the legacy <c>_signatures</c> stream.</summary>
        public bool HasLegacyBinarySignatureStream { get; }
        /// <summary>Whether a binary PowerPoint package contains the legacy <c>_xmlsignatures</c> storage.</summary>
        public bool HasLegacyXmlSignatureStorage { get; }
        /// <summary>Save policy the report was produced under. Inspection outside a save reports the default <see cref="OfficeSignatureMutationPolicy.BlockSave"/>.</summary>
        public OfficeSignatureMutationPolicy Policy { get; }
        /// <summary>Policy action taken.</summary>
        public PowerPointSignatureMutationAction Action { get; }
        /// <summary>Whether any signature metadata was detected.</summary>
        public bool HasSignatureMetadata => HasOriginPart || XmlSignaturePartCount > 0
            || HasApplicationSignatureFlag || HasLegacyBinarySignatureStream
            || HasLegacyXmlSignatureStorage;

        /// <summary>Serializes the report as deterministic JSON.</summary>
        public string ToJson() => new StringBuilder()
            .Append("{\"hasOriginPart\":").Append(HasOriginPart ? "true" : "false")
            .Append(",\"xmlSignaturePartCount\":").Append(XmlSignaturePartCount)
            .Append(",\"hasApplicationSignatureFlag\":").Append(HasApplicationSignatureFlag ? "true" : "false")
            .Append(",\"hasLegacyBinarySignatureStream\":").Append(HasLegacyBinarySignatureStream ? "true" : "false")
            .Append(",\"hasLegacyXmlSignatureStorage\":").Append(HasLegacyXmlSignatureStorage ? "true" : "false")
            .Append(",\"policy\":\"").Append(Policy)
            .Append("\",\"action\":\"").Append(Action).Append("\"}").ToString();
    }

    /// <summary>Raised when the signature mutation policy blocks a save.</summary>
    public sealed class PowerPointSignedDocumentMutationException : InvalidOperationException {
        internal PowerPointSignedDocumentMutationException(PowerPointSignatureReport report)
            : base("Saving would mutate a presentation that contains digital-signature metadata. " +
                   "Choose RemoveInvalidatedSignatures or PreserveSignatureMarkup explicitly to continue.") {
            Report = report;
        }

        /// <summary>Signature evidence that caused the block.</summary>
        public PowerPointSignatureReport Report { get; }
    }

    public sealed partial class PowerPointDocument {
        internal PowerPointSignatureReport? LastSignatureReport { get; private set; }
        private bool _loadedWithSignatureCarrier;

        /// <summary>Inspects package signature metadata without mutating it.</summary>
        public PowerPointSignatureReport InspectSignatures() {
            ThrowIfDisposed();
            LastSignatureReport = CreateSignatureReport(OfficeSignatureMutationPolicy.BlockSave,
                PowerPointSignatureMutationAction.None);
            return LastSignatureReport;
        }

        private OfficeSignatureSaveGuard? _signatureGuard;
        private PowerPointSignatureReport? _signatureReportBeforeRemoval;

        /// <summary>Puts back the signatures a save removed when that save fails or is cancelled.</summary>
        private OfficeSignatureSaveGuard SignatureGuard => _signatureGuard ??= new OfficeSignatureSaveGuard(backup => {
            // A binary presentation keeps its signatures until it is written, so only the recorded action goes back.
            LastSignatureReport = _signatureReportBeforeRemoval;
            if (EditablePackage is not { } package) return;
            backup.Restore(package);
            InvalidatePackageRelationships();
            MarkPackageEdited();
        });

        private void ApplySignatureMutationPolicy(PowerPointSaveOptions? options) {
            OfficeSignatureMutationPolicy policy = options?.SignatureMutationPolicy
                ?? OfficeSignatureMutationPolicy.BlockSave;
            PowerPointSignatureReport inspection = CreateSignatureReport(policy, PowerPointSignatureMutationAction.None);
            if (!inspection.HasSignatureMetadata) {
                LastSignatureReport = inspection;
                return;
            }

            PowerPointSignatureMutationAction action;
            if (policy == OfficeSignatureMutationPolicy.BlockSave) {
                action = PowerPointSignatureMutationAction.Blocked;
            } else if (policy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) {
                OfficeOpcEditablePackage editable = EditablePackage
                    ?? throw new InvalidOperationException("The presentation does not have an editable package.");
                if (SignatureGuard.Capture(editable)) _signatureReportBeforeRemoval = LastSignatureReport;
                RemoveOwnedSignatureCarriers(editable);
                action = PowerPointSignatureMutationAction.Removed;
            } else {
                action = PowerPointSignatureMutationAction.Preserved;
            }

            LastSignatureReport = new PowerPointSignatureReport(inspection.HasOriginPart,
                inspection.XmlSignaturePartCount, inspection.HasApplicationSignatureFlag,
                inspection.HasLegacyBinarySignatureStream, inspection.HasLegacyXmlSignatureStorage, policy, action);
            if (action == PowerPointSignatureMutationAction.Blocked)
                throw new PowerPointSignedDocumentMutationException(LastSignatureReport);
        }

        private void RemoveOwnedSignatureCarriers(OfficeOpcEditablePackage package) {
            string? origin = FirstRelated(package, null, DigitalSignatureOriginRelationshipType, out string? id);
            if (origin != null && id != null) {
                RemoveSignatureRelationship(package.GetRelationships(null), id);
                PruneDetachedPartGraph(package, origin);
                InvalidatePackageRelationships();
                MarkPackageEdited();
            }
            string? properties = FirstRelated(package, null, ExtendedPropertiesRelationshipType, out _);
            if (properties != null && GetPackageXml(properties) is { } markup) {
                int version = markup.Version;
                RemoveApplicationSignatureMetadata(markup);
                if (markup.Version != version) MarkPackageEdited();
            }
        }

        private PowerPointSignatureReport CreateSignatureReport(OfficeSignatureMutationPolicy policy,
            PowerPointSignatureMutationAction action) {
            if (_legacyPptPackage is { } legacy) {
                return new PowerPointSignatureReport(false, 0, false,
                    legacy.HasBinarySignatureStream, legacy.HasXmlSignatureStorage, policy, action);
            }

            OfficePackageSignatureInfo? signature = null;
            if (_loadedWithSignatureCarrier) {
                var options = new OfficePackageSignatureInspectionOptions { VerifyDigests = false };
                bool storedPackageIsCurrent = !_pendingEdits;
                signature = storedPackageIsCurrent && _packageStream is { CanRead: true, CanSeek: true } source
                    ? OfficePackageSignatureService.Inspect(source, options)
                    : OfficePackageSignatureService.Inspect(CapturePackageBytes(processMarkupCompatibility: false), options);
            }

            return new PowerPointSignatureReport(signature?.HasDigitalSignatureOriginPart == true,
                signature?.SignatureParts.Count ?? 0, signature?.HasApplicationSignatureMetadata == true,
                false, false, policy, action);
        }
    }
}
