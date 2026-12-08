using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Security;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Inspects package-level digital-signature metadata of the document as it is now, without validating digests or cryptographic trust.
        /// Save the document and use <see cref="ValidateSignatures(Stream, IOfficeSecurityProvider, OfficePackageSignatureValidationOptions?)"/> to validate it.
        /// </summary>
        public WordSignatureInfo InspectSignatures() {
            WordPackageModel model = Model;
            OfficeIMO.Security.OfficePackageSignatureInfo owned = OfficePackageSignatureService.Inspect(model.CurrentBytes(),
                new OfficePackageSignatureInspectionOptions { VerifyDigests = false });
            return CreateWordSignatureInfo(owned, hasLiveOrigin: model.HasPackageSignatureMarkup, ApplicationProperties.HasDigitalSignatureMetadata);
        }

        private static WordSignatureInfo CreateWordSignatureInfo(
            OfficeIMO.Security.OfficePackageSignatureInfo shared,
            bool hasLiveOrigin,
            bool hasLiveApplicationMetadata) {
            WordSignaturePartInfo[] parts = shared.SignatureParts.Select(part =>
                new WordSignaturePartInfo(
                    part.Uri,
                    OfficeOpcContentTypes.DigitalSignatureXmlSignature,
                    relationshipId: null,
                    part.Length,
                    part.SignatureMethodAlgorithm,
                    part.SignedReferences.Select(reference => reference.DigestMethodAlgorithm)
                        .Where(algorithm => !string.IsNullOrWhiteSpace(algorithm))
                        .Select(algorithm => algorithm!)
                        .Distinct(StringComparer.Ordinal)
                        .ToArray(),
                    part.SignedReferences.Select(reference => new WordSignatureReferenceInfo(
                        reference.Uri,
                        reference.DigestMethodAlgorithm,
                        reference.DigestValue,
                        reference.IsPackagePartReference,
                        reference.TargetPartUri,
                        reference.TargetPartExists,
                        reference.TransformAlgorithms,
                        reference.DigestVerificationStatus,
                        reference.DigestVerificationDetail)).ToArray(),
                    part.Timestamps.Select(timestamp => new WordSignatureTimestampInfo(
                        timestamp.Kind, timestamp.Value, timestamp.Format)).ToArray(),
                    part.X509SubjectNames,
                    part.ParseError,
                    part.IsReachableFromOrigin
                        ? Array.Empty<string>()
                        : new[] { "The XML signature part is not reachable through the package signature-origin relationship chain." }))
                .ToArray();
            var details = new List<string>(shared.Findings);
            if (!string.IsNullOrWhiteSpace(shared.OriginPartUri)) {
                details.Add("Digital signature origin part: " + shared.OriginPartUri);
            }
            details.AddRange(shared.SignatureParts.Select(part => "XML signature part: " + part.Uri));
            if (shared.HasApplicationSignatureMetadata || hasLiveApplicationMetadata) {
                details.Add("Extended application properties advertise digital signature metadata.");
            }
            return new WordSignatureInfo(
                shared.HasDigitalSignatureOriginPart || hasLiveOrigin,
                shared.OriginPartUri,
                originRelationshipId: null,
                shared.HasApplicationSignatureMetadata || hasLiveApplicationMetadata,
                parts,
                shared.Findings,
                details);
        }
    }
}
