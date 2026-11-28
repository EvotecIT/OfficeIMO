using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    internal enum OfficePackageSignatureDigestVerificationStatus {
        NotChecked,
        Passed,
        Failed,
        Unsupported
    }

    /// <summary>
    /// Describes package-level digital-signature metadata found in an Open XML package.
    /// </summary>
    internal sealed class OfficePackageSignatureInfo {
        internal OfficePackageSignatureInfo(
            bool hasDigitalSignatureOriginPart,
            string? originPartUri,
            string? originRelationshipId,
            bool hasApplicationSignatureMetadata,
            IReadOnlyList<OfficePackageSignaturePartInfo> signatureParts,
            IReadOnlyList<string> unsupportedDetails,
            IReadOnlyList<string> details,
            bool inspectionResourceLimitExceeded = false,
            long inspectionDigestWorkBytes = 0L) {
            HasDigitalSignatureOriginPart = hasDigitalSignatureOriginPart;
            OriginPartUri = originPartUri;
            OriginRelationshipId = originRelationshipId;
            HasApplicationSignatureMetadata = hasApplicationSignatureMetadata;
            SignatureParts = signatureParts;
            UnsupportedDetails = unsupportedDetails;
            Details = details;
            InspectionResourceLimitExceeded = inspectionResourceLimitExceeded;
            InspectionDigestWorkBytes = inspectionDigestWorkBytes;
        }

        /// <summary>Gets whether any package signature metadata was found.</summary>
        public bool HasSignatures => HasDigitalSignatureOriginPart || HasApplicationSignatureMetadata || SignatureParts.Count > 0;

        /// <summary>Gets whether the package contains a digital-signature origin part.</summary>
        public bool HasDigitalSignatureOriginPart { get; }

        /// <summary>Gets the signature origin part URI when present.</summary>
        public string? OriginPartUri { get; }

        /// <summary>Gets the package relationship id for the signature origin part when available.</summary>
        public string? OriginRelationshipId { get; }

        /// <summary>Gets whether application properties contain digital-signature metadata.</summary>
        public bool HasApplicationSignatureMetadata { get; }

        /// <summary>Gets XML signature parts discovered under the signature origin.</summary>
        public IReadOnlyList<OfficePackageSignaturePartInfo> SignatureParts { get; }

        /// <summary>Gets unsupported or unknown details callers should not treat as validation proof.</summary>
        public IReadOnlyList<string> UnsupportedDetails { get; }

        /// <summary>Gets human-readable package details suitable for feature reports.</summary>
        public IReadOnlyList<string> Details { get; }

        /// <summary>Gets whether inspection stopped before package-part traversal at a caller-owned resource limit.</summary>
        internal bool InspectionResourceLimitExceeded { get; }

        /// <summary>Gets package-reference digest work reserved during structural inspection.</summary>
        internal long InspectionDigestWorkBytes { get; }
    }

    /// <summary>
    /// Describes one XML signature part in an Open XML package.
    /// </summary>
    internal sealed class OfficePackageSignaturePartInfo {
        internal OfficePackageSignaturePartInfo(
            string uri,
            string contentType,
            string? relationshipId,
            long? length,
            string? signatureMethodAlgorithm,
            IReadOnlyList<string> digestMethodAlgorithms,
            IReadOnlyList<OfficePackageSignatureReferenceInfo> signedReferences,
            IReadOnlyList<OfficePackageSignatureTimestampInfo> timestamps,
            IReadOnlyList<string> x509SubjectNames,
            string? parseError,
            IReadOnlyList<string> unsupportedDetails) {
            Uri = uri;
            ContentType = contentType;
            RelationshipId = relationshipId;
            Length = length;
            SignatureMethodAlgorithm = signatureMethodAlgorithm;
            DigestMethodAlgorithms = digestMethodAlgorithms;
            SignedReferences = signedReferences;
            Timestamps = timestamps;
            X509SubjectNames = x509SubjectNames;
            ParseError = parseError;
            UnsupportedDetails = unsupportedDetails;
        }

        /// <summary>Gets the signature part URI.</summary>
        public string Uri { get; }

        /// <summary>Gets the signature part content type.</summary>
        public string ContentType { get; }

        /// <summary>Gets the relationship id from the signature origin part when available.</summary>
        public string? RelationshipId { get; }

        /// <summary>Gets the signature part byte length when the stream supports length.</summary>
        public long? Length { get; }

        /// <summary>Gets the XML DSig signature method algorithm when parseable.</summary>
        public string? SignatureMethodAlgorithm { get; }

        /// <summary>Gets XML DSig digest method algorithms when parseable.</summary>
        public IReadOnlyList<string> DigestMethodAlgorithms { get; }

        /// <summary>Gets XML DSig signed references discovered in the signature part.</summary>
        public IReadOnlyList<OfficePackageSignatureReferenceInfo> SignedReferences { get; }

        /// <summary>Gets timestamp declarations discovered in the signature XML.</summary>
        public IReadOnlyList<OfficePackageSignatureTimestampInfo> Timestamps { get; }

        /// <summary>Gets XML DSig X509 subject names when parseable.</summary>
        public IReadOnlyList<string> X509SubjectNames { get; }

        /// <summary>Gets the XML parse error, if the signature part could not be parsed.</summary>
        public string? ParseError { get; }

        /// <summary>Gets whether the XML signature part could not be parsed.</summary>
        public bool HasParseError => !string.IsNullOrWhiteSpace(ParseError);

        /// <summary>Gets unsupported or parse details for this signature part.</summary>
        public IReadOnlyList<string> UnsupportedDetails { get; }
    }

    /// <summary>
    /// Describes one XML DSig reference entry in a signature part.
    /// </summary>
    internal sealed class OfficePackageSignatureReferenceInfo {
        internal OfficePackageSignatureReferenceInfo(
            string? uri,
            string? digestMethodAlgorithm,
            string? digestValue,
            bool isPackagePartReference,
            string? targetPartUri,
            bool? targetPartExists,
            IReadOnlyList<string> transformAlgorithms,
            OfficePackageSignatureDigestVerificationStatus digestVerificationStatus,
            string? digestVerificationDetail) {
            Uri = uri;
            DigestMethodAlgorithm = digestMethodAlgorithm;
            DigestValue = digestValue;
            IsPackagePartReference = isPackagePartReference;
            TargetPartUri = targetPartUri;
            TargetPartExists = targetPartExists;
            TransformAlgorithms = transformAlgorithms;
            DigestVerificationStatus = digestVerificationStatus;
            DigestVerificationDetail = digestVerificationDetail;
        }

        /// <summary>Gets the XML DSig Reference URI value.</summary>
        public string? Uri { get; }

        /// <summary>Gets the reference digest method algorithm when parseable.</summary>
        public string? DigestMethodAlgorithm { get; }

        /// <summary>Gets the reference digest value when parseable.</summary>
        public string? DigestValue { get; }

        /// <summary>Gets whether the reference includes a digest value.</summary>
        public bool HasDigestValue => !string.IsNullOrWhiteSpace(DigestValue);

        /// <summary>Gets whether the reference points at an OPC package part URI.</summary>
        public bool IsPackagePartReference { get; }

        /// <summary>Gets the normalized target package part URI when the reference points at a package part.</summary>
        public string? TargetPartUri { get; }

        /// <summary>Gets whether the target package part exists, or null when the reference is not a package part reference.</summary>
        public bool? TargetPartExists { get; }

        /// <summary>Gets XML DSig transform algorithms declared on the reference.</summary>
        public IReadOnlyList<string> TransformAlgorithms { get; }

        /// <summary>Gets bounded digest-verification status after applying supported OPC transforms.</summary>
        public OfficePackageSignatureDigestVerificationStatus DigestVerificationStatus { get; }

        /// <summary>Gets a deterministic digest-verification detail or unsupported reason.</summary>
        public string? DigestVerificationDetail { get; }
    }

    /// <summary>
    /// Describes timestamp metadata declared inside one XML signature part.
    /// </summary>
    internal sealed class OfficePackageSignatureTimestampInfo {
        internal OfficePackageSignatureTimestampInfo(string kind, string? value, string? format) {
            Kind = kind;
            Value = value;
            Format = format;
        }

        /// <summary>Gets the recognized timestamp declaration kind.</summary>
        public string Kind { get; }

        /// <summary>Gets the timestamp value when the declaration exposes one as text.</summary>
        public string? Value { get; }

        /// <summary>Gets the timestamp format when the declaration exposes one.</summary>
        public string? Format { get; }
    }

    /// <summary>
    /// Inspects Open Packaging Convention signature metadata without performing cryptographic validation.
    /// </summary>
    internal static partial class OfficePackageSignatureInspector {
        internal static OfficePackageSignatureInfo Inspect(
            WordSignatureParts source,
            WordSignatureValidationOptions options,
            bool verifyDigests = true,
            Func<bool>? readCurrentApplicationMetadata = null) {
            WordSignatureParts.Part? originPart = source.Origin;
            bool storedApplicationMetadata = source.HasApplicationMetadata;
            bool hasApplicationSignatureMetadata = readCurrentApplicationMetadata?.Invoke() ?? storedApplicationMetadata;
            int maxSignedReferences = options.MaxSignedReferences;
            long maxTotalDigestBytes = options.MaxTotalDigestBytes;
            int maxCertificates = options.MaxCertificates;
            long maxCertificateBytes = options.MaxCertificateBytes;
            long maxTotalCertificateBytes = options.MaxTotalCertificateBytes;
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxCertificates);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxCertificateBytes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxTotalCertificateBytes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxSignedReferences);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxTotalDigestBytes);

            var signatureParts = new List<OfficePackageSignaturePartInfo>();
            var unsupportedDetails = new List<string>();
            var details = new List<string>();
            var certificateByteBudget = new OfficePackageCertificateByteBudget(maxTotalCertificateBytes);
            string? originRelationshipId = null;

            OfficePackageSignatureArchive? signatureArchive = null;
            if (verifyDigests) {
                try {
                    signatureArchive = source.Archive;
                } catch (Exception exception) when (exception is OfficePackageSignatureResourceLimitException || exception is InvalidDataException) {
                    string failure = "Digest inspection was not performed because the bounded OPC archive could not be opened: " + exception.Message;
                    return new OfficePackageSignatureInfo(
                        originPart != null, originPart?.Uri, originRelationshipId: null, hasApplicationSignatureMetadata,
                        Array.Empty<OfficePackageSignaturePartInfo>(), new[] { failure },
                        new[] { "Digital-signature inspection stopped before Open XML package-part traversal because the bounded OPC archive could not be opened." },
                        inspectionResourceLimitExceeded: true);
                }
            }

            bool digestWorkLimitExceeded = false;
            long digestInspectionWorkBytes = 0L;
            if (originPart != null) {
                originRelationshipId = originPart.RelationshipId;
                string originDetail = "Digital signature origin part: " + originPart.Uri;
                if (!string.IsNullOrWhiteSpace(originRelationshipId)) {
                    originDetail += " (" + originRelationshipId + ")";
                }

                details.Add(originDetail + ".");

                var digestWorkBudget = new OfficePackageDigestWorkBudget(maxTotalDigestBytes);
                foreach (WordSignatureParts.Part signaturePart in originPart.XmlSignatureParts) {
                    OfficePackageSignaturePartInfo partInfo = InspectSignaturePart(
                        signaturePart,
                        source,
                        signatureArchive,
                        options.MaxPartBytes,
                        maxSignedReferences,
                        digestWorkBudget,
                        options.MaxSignatureBytes,
                        maxCertificates,
                        maxCertificateBytes,
                        certificateByteBudget,
                        verifyDigests);
                    signatureParts.Add(partInfo);
                    details.Add(DescribeSignaturePart(partInfo));
                    AddParseDetails(details, "Signature method", partInfo.SignatureMethodAlgorithm);
                    AddParseDetails(details, "Digest methods", partInfo.DigestMethodAlgorithms);
                    AddReferenceDetails(details, partInfo.SignedReferences);
                    AddTimestampDetails(details, partInfo.Timestamps);
                    AddParseDetails(details, "X509 subjects", partInfo.X509SubjectNames);
                    unsupportedDetails.AddRange(partInfo.UnsupportedDetails);
                    if (digestWorkBudget.IsExceeded) {
                        digestWorkLimitExceeded = true;
                        break;
                    }
                }
                digestInspectionWorkBytes = digestWorkBudget.ConsumedBytes;
            }

            if (hasApplicationSignatureMetadata) {
                details.Add("Extended application properties contain digital signature metadata.");
            }

            if (originPart != null || hasApplicationSignatureMetadata || signatureParts.Count > 0) {
                details.Add("Signature metadata was inspected independently of caller trust policy.");
            }

            return new OfficePackageSignatureInfo(
                originPart != null,
                originPart?.Uri,
                originRelationshipId,
                hasApplicationSignatureMetadata,
                signatureParts,
                unsupportedDetails.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(),
                details.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(),
                inspectionResourceLimitExceeded: digestWorkLimitExceeded,
                inspectionDigestWorkBytes: digestInspectionWorkBytes);
        }

        private static OfficePackageSignaturePartInfo InspectSignaturePart(
            WordSignatureParts.Part signaturePart,
            WordSignatureParts source,
            OfficePackageSignatureArchive? signatureArchive,
            long maxPartBytes,
            int maxSignedReferences,
            OfficePackageDigestWorkBudget digestWorkBudget,
            long maxSignatureBytes,
            int maxCertificates,
            long maxCertificateBytes,
            OfficePackageCertificateByteBudget certificateByteBudget,
            bool verifyDigests) {
            var unsupportedDetails = new List<string>();
            string relationshipId = signaturePart.RelationshipId;
            string? signatureMethod = null;
            string? parseError = null;
            long? length = null;
            var digestMethods = new List<string>();
            var signedReferences = new List<OfficePackageSignatureReferenceInfo>();
            var timestamps = new List<OfficePackageSignatureTimestampInfo>();
            var subjectNames = new List<string>();

            try {
                length = signaturePart.Length;
                if (length.Value > maxSignatureBytes)
                    throw new InvalidDataException("The XML signature part exceeds the " + maxSignatureBytes + " byte inspection limit.");
                using OfficePooledBytes content = signaturePart.ReadPooled(maxSignatureBytes);
                using var stream = new MemoryStream(content.Array, 0, content.Length, writable: false);

                using var reader = System.Xml.XmlReader.Create(stream, new System.Xml.XmlReaderSettings {
                    DtdProcessing = System.Xml.DtdProcessing.Prohibit,
                    XmlResolver = null,
                    MaxCharactersInDocument = maxSignatureBytes
                });
                XDocument xml = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
                XNamespace ds = "http://www.w3.org/2000/09/xmldsig#";
                signatureMethod = xml.Descendants(ds + "SignatureMethod")
                    .Select(element => (string?)element.Attribute("Algorithm"))
                    .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
                digestMethods.AddRange(xml.Descendants(ds + "DigestMethod")
                    .Select(element => (string?)element.Attribute("Algorithm"))
                    .Where(value => !string.IsNullOrWhiteSpace(value))
                    .Select(value => value!)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(value => value, StringComparer.OrdinalIgnoreCase));
                IReadOnlyList<XElement> referencesToInspect = GetAuthenticatedReferences(
                    xml,
                    ds,
                    unsupportedDetails,
                    maxSignedReferences,
                    out int authenticatedReferenceCount);
                ValidateDigestWorkBudget(
                    referencesToInspect,
                    authenticatedReferenceCount,
                    signatureArchive,
                    maxSignedReferences,
                    digestWorkBudget);
                signedReferences.AddRange(referencesToInspect
                    .Select(reference => InspectSignedReference(reference, ds, source, signatureArchive, maxPartBytes, verifyDigests)));
                timestamps.AddRange(ReadSignatureTimestamps(xml));
                unsupportedDetails.AddRange(signedReferences
                    .Where(reference => reference.DigestVerificationStatus == OfficePackageSignatureDigestVerificationStatus.Unsupported)
                    .Select(reference => reference.DigestVerificationDetail)
                    .Where(detail => !string.IsNullOrWhiteSpace(detail))
                    .Select(detail => detail!));
                IReadOnlyList<XElement> x509DataElements = GetSignerX509DataElements(xml, ds);
                subjectNames.AddRange(x509DataElements.SelectMany(element => element.Elements(ds + "X509SubjectName"))
                    .Select(element => element.Value.Trim())
                    .Where(value => value.Length > 0)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(value => value, StringComparer.OrdinalIgnoreCase));
                IReadOnlyList<XElement> embeddedCertificates = x509DataElements
                    .SelectMany(element => element.Elements(ds + "X509Certificate"))
                    .ToArray();
                int embeddedCertificateCount = embeddedCertificates.Count;
                int relatedCertificateCount = signaturePart.Parts.Count(IsSignatureCertificatePart);
                if (embeddedCertificateCount + relatedCertificateCount > maxCertificates) {
                    throw new InvalidDataException("The XML signature exceeds the " + maxCertificates + " certificate limit.");
                }
                subjectNames.AddRange(ReadEmbeddedCertificateSubjects(embeddedCertificates, signaturePart.Uri, maxCertificateBytes, certificateByteBudget, unsupportedDetails));
                subjectNames.AddRange(ReadRelatedCertificateSubjects(signaturePart, maxCertificateBytes, certificateByteBudget, unsupportedDetails));
                timestamps = timestamps
                    .OrderBy(timestamp => timestamp.Kind, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(timestamp => timestamp.Value, StringComparer.OrdinalIgnoreCase)
                    .ToList();
                subjectNames = subjectNames
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
                    .ToList();
            } catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is System.Xml.XmlException || ex is InvalidOperationException || ex is InvalidDataException) {
                parseError = ex.Message;
                unsupportedDetails.Add("Unable to parse XML signature part " + signaturePart.Uri + ": " + ex.Message);
            }

            return new OfficePackageSignaturePartInfo(
                signaturePart.Uri,
                signaturePart.ContentType,
                relationshipId,
                length,
                signatureMethod,
                digestMethods.ToArray(),
                signedReferences.ToArray(),
                timestamps.ToArray(),
                subjectNames.ToArray(),
                parseError,
                unsupportedDetails.ToArray());
        }

        private static IReadOnlyList<XElement> GetAuthenticatedReferences(
            XDocument xml,
            XNamespace ds,
            List<string> unsupportedDetails,
            int maxSignedReferences,
            out int authenticatedReferenceCount) {
            XElement? signedInfo = xml.Root?.Element(ds + "SignedInfo");
            List<XElement> signedInfoReferences = signedInfo?.Elements(ds + "Reference").ToList()
                ?? new List<XElement>();
            authenticatedReferenceCount = signedInfoReferences.Count;
            if (authenticatedReferenceCount > maxSignedReferences) {
                throw new InvalidDataException("The XML signature contains more than " + maxSignedReferences + " authenticated references.");
            }

            var authenticatedManifests = new HashSet<XElement>();
            XElement[] allManifests = xml.Descendants(ds + "Manifest").ToArray();
            Dictionary<string, XElement?> elementsById = BuildUniqueElementIdIndex(xml);

            foreach (XElement signedReference in signedInfoReferences) {
                string uri = ((string?)signedReference.Attribute("URI"))?.Trim() ?? string.Empty;
                if (uri.Length == 0) {
                    continue;
                }
                if (!uri.StartsWith("#", StringComparison.Ordinal) || uri.Length == 1) continue;

                string id = uri.Substring(1);
                if (!elementsById.TryGetValue(id, out XElement? target) || target == null) continue;
                XElement[] targetManifests = target
                    .DescendantsAndSelf()
                    .Where(element => element.Name == ds + "Manifest")
                    .ToArray();
                if (targetManifests.Length == 0) continue;
                if (!FragmentReferencePreservesCompleteSubtree(signedReference, target, ds)) {
                    unsupportedDetails.Add("Ignored package references from an XML DSig Manifest because its SignedInfo fragment reference uses a transform that does not preserve the complete target subtree.");
                    continue;
                }
                foreach (XElement manifest in targetManifests) {
                    if (!authenticatedManifests.Add(manifest)) continue;
                    authenticatedReferenceCount = checked(authenticatedReferenceCount + manifest.Elements(ds + "Reference").Count());
                    if (authenticatedReferenceCount > maxSignedReferences) {
                        throw new InvalidDataException("The XML signature contains more than " + maxSignedReferences + " authenticated references.");
                    }
                }
            }

            if (allManifests.Any(manifest => !authenticatedManifests.Contains(manifest))) {
                unsupportedDetails.Add("Ignored package references from an XML DSig Manifest that is not authenticated by SignedInfo.");
            }

            List<XElement> result = signedInfoReferences
                .Where(reference => NormalizePackagePartReference((string?)reference.Attribute("URI")) != null)
                .Concat(authenticatedManifests.SelectMany(manifest => manifest.Elements(ds + "Reference")))
                .Distinct()
                .ToList();
            return result.Count > 0 ? result : signedInfoReferences;
        }

        private static Dictionary<string, XElement?> BuildUniqueElementIdIndex(XDocument xml) {
            var elementsById = new Dictionary<string, XElement?>(StringComparer.Ordinal);
            if (xml.Root == null) return elementsById;

            foreach (XElement element in xml.Root.DescendantsAndSelf()) {
                foreach (XAttribute attribute in element.Attributes().Where(attribute =>
                             attribute.Name.Namespace == XNamespace.None &&
                             (attribute.Name.LocalName == "Id" || attribute.Name.LocalName == "ID" || attribute.Name.LocalName == "id"))) {
                    string id = attribute.Value;
                    if (!elementsById.TryGetValue(id, out XElement? existing)) {
                        elementsById[id] = element;
                    } else if (!ReferenceEquals(existing, element)) {
                        elementsById[id] = null;
                    }
                }
            }
            return elementsById;
        }

        private static bool FragmentReferencePreservesCompleteSubtree(
            XElement reference,
            XElement target,
            XNamespace ds) {
            XElement? transforms = reference.Element(ds + "Transforms");
            if (transforms == null) return true;

            return transforms.Elements(ds + "Transform").All(transform => {
                string? algorithm = ((string?)transform.Attribute("Algorithm"))?.Trim();
                if (algorithm == "http://www.w3.org/2000/09/xmldsig#enveloped-signature") {
                    return !target.DescendantsAndSelf(ds + "Signature").Any();
                }
                return algorithm == "http://www.w3.org/TR/2001/REC-xml-c14n-20010315" ||
                       algorithm == "http://www.w3.org/TR/2001/REC-xml-c14n-20010315#WithComments" ||
                       algorithm == "http://www.w3.org/2001/10/xml-exc-c14n#" ||
                       algorithm == "http://www.w3.org/2001/10/xml-exc-c14n#WithComments";
            });
        }

        private static IReadOnlyList<OfficePackageSignatureTimestampInfo> ReadSignatureTimestamps(XDocument xml) {
            var timestamps = new List<OfficePackageSignatureTimestampInfo>();

            foreach (XElement signatureTime in xml.Descendants().Where(element =>
                element.Name.LocalName.Equals("SignatureTime", StringComparison.OrdinalIgnoreCase))) {
                string? value = FindDescendantValue(signatureTime, "Value");
                string? format = FindDescendantValue(signatureTime, "Format");
                if (!string.IsNullOrWhiteSpace(value) || !string.IsNullOrWhiteSpace(format)) {
                    timestamps.Add(new OfficePackageSignatureTimestampInfo("OPC SignatureTime", value, format));
                }
            }

            foreach (XElement signingTime in xml.Descendants().Where(element =>
                element.Name.LocalName.Equals("SigningTime", StringComparison.OrdinalIgnoreCase))) {
                string? value = NormalizeText(signingTime.Value);
                if (!string.IsNullOrWhiteSpace(value)) {
                    timestamps.Add(new OfficePackageSignatureTimestampInfo("XAdES SigningTime", value, null));
                }
            }

            return timestamps
                .GroupBy(timestamp => (timestamp.Kind + "\u001f" + timestamp.Value + "\u001f" + timestamp.Format), StringComparer.OrdinalIgnoreCase)
                .Select(group => group.First())
                .OrderBy(timestamp => timestamp.Kind, StringComparer.OrdinalIgnoreCase)
                .ThenBy(timestamp => timestamp.Value, StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }

        private static string? FindDescendantValue(XElement element, string localName) {
            return element
                .Descendants()
                .Where(descendant => descendant.Name.LocalName.Equals(localName, StringComparison.OrdinalIgnoreCase))
                .Select(descendant => NormalizeText(descendant.Value))
                .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
        }

        private static string? NormalizeText(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return null;
            }

            return value!.Trim();
        }

        private static OfficePackageSignatureReferenceInfo InspectSignedReference(
            XElement reference,
            XNamespace ds,
            WordSignatureParts source,
            OfficePackageSignatureArchive? signatureArchive,
            long maxPartBytes,
            bool verifyDigest) {
            string? uri = ((string?)reference.Attribute("URI"))?.Trim();
            string? digestMethod = reference.Element(ds + "DigestMethod")?.Attribute("Algorithm")?.Value;
            string? digestValue = reference.Element(ds + "DigestValue")?.Value.Trim();
            string? targetPartUri = NormalizePackagePartReference(uri);
            bool? targetPartExists = targetPartUri == null ? null : source.ContainsPart(targetPartUri);
            string[] transformAlgorithms = reference
                .Descendants(ds + "Transform")
                .Select(element => (string?)element.Attribute("Algorithm"))
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Select(value => value!)
                .ToArray();
            DigestVerificationResult digestVerification = VerifyReferenceDigest(
                targetPartUri,
                targetPartExists,
                digestMethod,
                digestValue,
                reference,
                signatureArchive,
                maxPartBytes,
                verifyDigest);

            return new OfficePackageSignatureReferenceInfo(
                uri,
                string.IsNullOrWhiteSpace(digestMethod) ? null : digestMethod,
                string.IsNullOrWhiteSpace(digestValue) ? null : digestValue,
                targetPartUri != null,
                targetPartUri,
                targetPartExists,
                transformAlgorithms,
                digestVerification.Status,
                digestVerification.Detail);
        }

        private static DigestVerificationResult VerifyReferenceDigest(
            string? targetPartUri,
            bool? targetPartExists,
            string? digestMethod,
            string? digestValue,
            XElement reference,
            OfficePackageSignatureArchive? signatureArchive,
            long maxPartBytes,
            bool verifyDigest) {
            if (string.IsNullOrWhiteSpace(targetPartUri) || targetPartExists != true) {
                return DigestVerificationResult.NotChecked(null);
            }

            if (string.IsNullOrWhiteSpace(digestMethod) || string.IsNullOrWhiteSpace(digestValue)) {
                return DigestVerificationResult.NotChecked(null);
            }

            if (!verifyDigest) {
                return DigestVerificationResult.NotChecked(
                    "Digest verification was deferred because this call inspects signature metadata only.");
            }

            if (signatureArchive == null)
                return DigestVerificationResult.NotChecked("Digest verification could not open the bounded OPC archive.");
            OfficePackageDigestResult transformed = signatureArchive.VerifyReference(reference, maxPartBytes);
            return transformed.Status switch {
                OfficePackageSignatureValidationState.Passed => DigestVerificationResult.Passed(transformed.Detail),
                OfficePackageSignatureValidationState.Failed => DigestVerificationResult.Failed(transformed.Detail),
                OfficePackageSignatureValidationState.Unsupported => DigestVerificationResult.Unsupported(transformed.Detail),
                _ => DigestVerificationResult.NotChecked(transformed.Detail)
            };
        }

        private static string? NormalizePackagePartReference(string? uri) {
            if (string.IsNullOrWhiteSpace(uri)) {
                return null;
            }

            string trimmed = uri!.Trim();
            if (trimmed.StartsWith("#", StringComparison.Ordinal)) {
                return null;
            }

            if (!trimmed.StartsWith("/", StringComparison.Ordinal)) {
                if (Uri.TryCreate(trimmed, UriKind.Absolute, out Uri? absoluteUri) && !string.IsNullOrWhiteSpace(absoluteUri.Scheme)) {
                    return null;
                }

                return null;
            }

            int fragmentIndex = trimmed.IndexOf('#');
            if (fragmentIndex >= 0) {
                return null;
            }

            int queryIndex = trimmed.IndexOf('?');
            if (queryIndex >= 0) {
                trimmed = trimmed.Substring(0, queryIndex);
            }

            return trimmed.Length == 0 ? null : trimmed;
        }

        private static string DescribeSignaturePart(OfficePackageSignaturePartInfo partInfo) {
            string detail = "XML signature part: " + partInfo.Uri;
            if (!string.IsNullOrWhiteSpace(partInfo.RelationshipId)) {
                detail += " (" + partInfo.RelationshipId + ")";
            }

            if (partInfo.Length.HasValue) {
                detail += ", " + partInfo.Length.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) + " bytes";
            }

            return detail + ".";
        }

        private static void AddParseDetails(List<string> details, string label, string? value) {
            if (!string.IsNullOrWhiteSpace(value)) {
                details.Add(label + ": " + value + ".");
            }
        }

        private static void AddParseDetails(List<string> details, string label, IReadOnlyList<string> values) {
            if (values.Count > 0) {
                details.Add(label + ": " + string.Join(", ", values) + ".");
            }
        }

        private static void AddReferenceDetails(List<string> details, IReadOnlyList<OfficePackageSignatureReferenceInfo> references) {
            foreach (OfficePackageSignatureReferenceInfo reference in references) {
                string referenceUri = string.IsNullOrWhiteSpace(reference.Uri) ? "(empty)" : reference.Uri!;
                string detail = "Signed reference: " + referenceUri;
                if (!string.IsNullOrWhiteSpace(reference.DigestMethodAlgorithm)) {
                    detail += " (" + reference.DigestMethodAlgorithm + ")";
                }

                detail += reference.HasDigestValue ? " with digest value" : " without digest value";

                if (reference.IsPackagePartReference) {
                    detail += reference.TargetPartExists == true ? " targets an existing package part" : " targets a missing package part";
                } else {
                    detail += " is not a package part reference";
                }

                details.Add(detail + ".");
                if (!string.IsNullOrWhiteSpace(reference.DigestVerificationDetail)) {
                    details.Add(reference.DigestVerificationDetail!);
                }
            }
        }

        private static void AddTimestampDetails(List<string> details, IReadOnlyList<OfficePackageSignatureTimestampInfo> timestamps) {
            foreach (OfficePackageSignatureTimestampInfo timestamp in timestamps) {
                string detail = "Signature timestamp: " + timestamp.Kind;
                if (!string.IsNullOrWhiteSpace(timestamp.Value)) {
                    detail += " value " + timestamp.Value;
                }

                if (!string.IsNullOrWhiteSpace(timestamp.Format)) {
                    detail += " (" + timestamp.Format + ")";
                }

                details.Add(detail + ".");
            }
        }

        private sealed class DigestVerificationResult {
            private DigestVerificationResult(OfficePackageSignatureDigestVerificationStatus status, string? detail) {
                Status = status;
                Detail = detail;
            }

            internal OfficePackageSignatureDigestVerificationStatus Status { get; }

            internal string? Detail { get; }

            internal static DigestVerificationResult NotChecked(string? detail) {
                return new DigestVerificationResult(OfficePackageSignatureDigestVerificationStatus.NotChecked, detail);
            }

            internal static DigestVerificationResult Passed(string detail) {
                return new DigestVerificationResult(OfficePackageSignatureDigestVerificationStatus.Passed, detail);
            }

            internal static DigestVerificationResult Failed(string detail) {
                return new DigestVerificationResult(OfficePackageSignatureDigestVerificationStatus.Failed, detail);
            }

            internal static DigestVerificationResult Unsupported(string detail) {
                return new DigestVerificationResult(OfficePackageSignatureDigestVerificationStatus.Unsupported, detail);
            }
        }
    }
}
