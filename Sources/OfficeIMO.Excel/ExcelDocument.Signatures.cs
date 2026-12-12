using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Security;

namespace OfficeIMO.Excel {
    /// <summary>Describes digital-signature package metadata found in an Excel workbook.</summary>
    public sealed class ExcelSignatureInfo {
        internal ExcelSignatureInfo(
            bool hasDigitalSignatureOriginPart,
            int xmlSignaturePartCount,
            bool hasApplicationSignatureMetadata) {
            HasDigitalSignatureOriginPart = hasDigitalSignatureOriginPart;
            XmlSignaturePartCount = xmlSignaturePartCount;
            HasApplicationSignatureMetadata = hasApplicationSignatureMetadata;
        }

        /// <summary>Gets whether any package signature metadata was found.</summary>
        public bool HasSignatures => HasDigitalSignatureOriginPart
            || XmlSignaturePartCount > 0
            || HasApplicationSignatureMetadata;

        /// <summary>Gets whether the package contains a digital-signature origin part.</summary>
        public bool HasDigitalSignatureOriginPart { get; }

        /// <summary>Gets the number of XML signature parts under the signature origin.</summary>
        public int XmlSignaturePartCount { get; }

        /// <summary>Gets whether extended application properties contain digital-signature metadata.</summary>
        public bool HasApplicationSignatureMetadata { get; }
    }

    /// <summary>Raised when save policy blocks rewriting a signed Excel workbook.</summary>
    public sealed class ExcelSignedWorkbookMutationException : InvalidOperationException {
        internal ExcelSignedWorkbookMutationException(ExcelSignatureInfo signatureInfo)
            : base("Saving would rewrite an Excel workbook that contains digital-signature metadata. "
                + "Choose RemoveInvalidatedSignatures or PreserveSignatureMarkup explicitly to continue.") {
            SignatureInfo = signatureInfo;
        }

        /// <summary>Gets the signature metadata that caused the save to be blocked.</summary>
        public ExcelSignatureInfo SignatureInfo { get; }
    }

    public partial class ExcelDocument {
        /// <summary>Inspects package-level digital-signature metadata without validating cryptographic trust.</summary>
        public ExcelSignatureInfo InspectSignatures() {
            var options = new OfficePackageSignatureInspectionOptions { VerifyDigests = false };
            if (IsPackageDeferred && !RequiresDeferredMaterialization
                && WithDeferredOpenGate(() => SnapshotIncludingRecordedCells(includePendingCustomProperties: true)) is { } owned) {
                OfficePackageSignatureInfo ownedInfo = OfficePackageSignatureService.Inspect(owned, options);
                return new ExcelSignatureInfo(ownedInfo.HasDigitalSignatureOriginPart,
                    ownedInfo.SignatureParts.Count, ownedInfo.HasApplicationSignatureMetadata);
            }

            using var snapshot = new MemoryStream();
            CommitPendingPartStreams();
            CopyMaterializedPackage(snapshot);
            OfficePackageSignatureInfo shared = OfficePackageSignatureService.Inspect(snapshot.ToArray(), options);
            return new ExcelSignatureInfo(shared.HasDigitalSignatureOriginPart || HasMaterializedSignatureOrigin(),
                Math.Max(shared.SignatureParts.Count, CountMaterializedPackageSignatures()),
                shared.HasApplicationSignatureMetadata || FindApplicationSignatureMarkup().Exists);
        }

        private OfficeXmlNode FindApplicationSignatureMarkup() => GetMaterializedPropertiesPart(ExcelPartKind.ApplicationProperties)
            .Root.Child(OfficeXmlNamespaces.ExtendedProperties, "DigSig");

        private OfficeSignatureSaveGuard? _signatureGuard;

        /// <summary>Puts back the signatures a save removed when that save fails or is cancelled.</summary>
        private OfficeSignatureSaveGuard SignatureGuard => _signatureGuard ??= new OfficeSignatureSaveGuard(backup => {
            // A failed save can leave no open package behind; the save error matters more than the signatures then.
            if (_packageValue == null && _deferredWorkbook == null) return;
            backup.Restore(Package.Opc);
            // The package no longer matches bytes that a writer recorded before the save failed.
            _packageContentTypesKnownNormalized = false;
            _simplePackageContentKnown = false;
            MarkPackageDirty();
        });

        private void ApplySignatureMutationPolicy(ExcelSaveOptions? options) {
            // A package clone exposes only what the live package does, so it is built only when there is something to report.
            if (!HasMaterializedSignatureOrigin() && FindApplicationSignatureMarkup().IsNone) {
                return;
            }

            ExcelSignatureInfo signatureInfo = InspectSignatures();
            if (!signatureInfo.HasSignatures) {
                return;
            }

            OfficeSignatureMutationPolicy policy = options?.SignatureMutationPolicy
                ?? OfficeSignatureMutationPolicy.BlockSave;
            if (policy == OfficeSignatureMutationPolicy.BlockSave) {
                throw new ExcelSignedWorkbookMutationException(signatureInfo);
            }

            if (policy != OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) {
                return;
            }

            SignatureGuard.Capture(Package.Opc);
            RemoveMaterializedPackageSignatureOrigin();
            ExcelPartRef applicationProperties = GetMaterializedPropertiesPart(ExcelPartKind.ApplicationProperties);
            OfficeXmlNode signature = applicationProperties.Root.Child(OfficeXmlNamespaces.ExtendedProperties, "DigSig");
            if (signature.Exists) {
                signature.Remove();
                applicationProperties.SaveRoot();
            }
        }
    }
}
