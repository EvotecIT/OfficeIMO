using System.Security.Cryptography.X509Certificates;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Security;

/// <summary>Dependency-light structural inspection and optional-provider validation for OPC package signatures.</summary>
internal static partial class OfficePackageSignatureService {
    private const string OriginRelationshipType =
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
    private const string SignatureRelationshipType =
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
    private const string SignatureContentType =
        "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
    private const string ExtendedPropertiesRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
    private const string ExtendedPropertiesContentType =
        "application/vnd.openxmlformats-officedocument.extended-properties+xml";
    private static readonly XNamespace DigitalSignatureNamespace = XmlDigitalSignatureAlgorithms.Namespace;

    /// <summary>
    /// Creates an OPC XML signature in a saved package. Throws for caller errors; reports every other failure in the result.
    /// </summary>
    public static OfficePackageSigningResult Sign(
        string path,
        IOfficeSecurityProvider securityProvider,
        X509Certificate2 signingCertificate,
        OfficePackageSigningOptions? options = null) {
        ArgumentNullException.ThrowIfNull(securityProvider);
        options ??= new OfficePackageSigningOptions();
        options.ValidateBeforeCommit ??= (stagingPath, signaturePartUri, _) => {
            var validationOptions = new OfficePackageSignatureValidationOptions {
                ValidateCertificateTrust = false
            };
            validationOptions.Inspection.MaxPackageBytes = options.MaxPackageBytes;
            validationOptions.Inspection.MaxPackageParts = options.MaxPackageParts;
            validationOptions.Inspection.MaxPartBytes = options.MaxPartBytes;
            validationOptions.Inspection.MaxTotalDigestBytes = options.MaxTotalDigestBytes;
            validationOptions.Inspection.MaxSignatureBytes = options.MaxSignatureBytes;
            validationOptions.Inspection.MaxSignedReferences = options.MaxSignedReferences;
            validationOptions.Inspection.MaxCertificates = options.MaxCertificates;
            validationOptions.Inspection.MaxCertificateBytes = options.MaxCertificateBytes;
            validationOptions.Inspection.MaxTotalCertificateBytes = options.MaxTotalCertificateBytes;
            validationOptions.Inspection.OnlySignaturePartUri = signaturePartUri;
            OfficePackageSignatureValidationReport report = Validate(stagingPath, securityProvider, validationOptions);
            // Only the created signature is checked: an existing broken signature must not block a countersignature.
            string createdPart = signaturePartUri.TrimStart('/');
            bool createdSignatureValid = report.SignatureInfo.SignatureDiscoveryComplete && report.Signatures.Any(signature =>
                string.Equals(signature.SignaturePart.Uri.TrimStart('/'), createdPart, StringComparison.OrdinalIgnoreCase) &&
                signature.IsCryptographicallyIntact);
            return createdSignatureValid
                ? null
                : "The created OPC package signature failed bounded cryptographic validation readback.";
        };
        return OfficePackageSignatureWriter.Sign(path, signingCertificate, securityProvider, options);
    }

    /// <summary>Inspects a saved OPC package without loading a host-specific document model.</summary>
    public static OfficePackageSignatureInfo Inspect(
        string path,
        OfficePackageSignatureInspectionOptions? options = null) {
        byte[] packageBytes = ReadPackage(path, options ?? new OfficePackageSignatureInspectionOptions());
        return Inspect(packageBytes, options);
    }

    /// <summary>Inspects encoded OPC package bytes.</summary>
    public static OfficePackageSignatureInfo Inspect(
        byte[] packageBytes,
        OfficePackageSignatureInspectionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(packageBytes);
        options ??= new OfficePackageSignatureInspectionOptions();
        options.Validate();
        if (packageBytes.LongLength > options.MaxPackageBytes) {
            throw new OfficeLimitExceededException("security", "MaxPackageBytes", options.MaxPackageBytes, message: "The OPC package exceeds the configured byte limit.");
        }

        using var archive = new OfficePackageSignatureArchive(
            packageBytes, options.MaxPackageParts, options.MaxPartBytes);
        return Inspect(archive, options);
    }

    /// <summary>Inspects a seekable encoded package in place, leaving the stream open at its original position.</summary>
    internal static OfficePackageSignatureInfo Inspect(
        Stream package,
        OfficePackageSignatureInspectionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(package);
        if (!package.CanRead || !package.CanSeek) throw new ArgumentException("Stream must be readable and seekable.", nameof(package));
        options ??= new OfficePackageSignatureInspectionOptions();
        options.Validate();
        if (package.Length > options.MaxPackageBytes) {
            throw new OfficeLimitExceededException("security", "MaxPackageBytes", options.MaxPackageBytes, message: "The OPC package exceeds the configured byte limit.");
        }

        long originalPosition = package.Position;
        try {
            package.Position = 0;
            using var archive = new OfficePackageSignatureArchive(
                package, ownsStream: false, options.MaxPackageParts, options.MaxPartBytes);
            return Inspect(archive, options);
        } finally {
            package.Position = originalPosition;
        }
    }

    /// <summary>Validates OPC reference digests, XML signature math, signer trust, and revocation through a caller provider.</summary>
    public static OfficePackageSignatureValidationReport Validate(
        string path,
        IOfficeSecurityProvider securityProvider,
        OfficePackageSignatureValidationOptions? options = null) {
        ArgumentNullException.ThrowIfNull(securityProvider);
        options ??= new OfficePackageSignatureValidationOptions();
        options.Inspection.VerifyDigests = true;
        options.Validate();
        byte[] packageBytes = ReadPackage(path, options.Inspection);
        return Validate(packageBytes, securityProvider, options);
    }

    /// <summary>Validates an original encoded package from a caller-owned stream with bounded reading.</summary>
    public static OfficePackageSignatureValidationReport Validate(
        Stream source,
        IOfficeSecurityProvider securityProvider,
        OfficePackageSignatureValidationOptions? options = null) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(securityProvider);
        options ??= new OfficePackageSignatureValidationOptions();
        options.Validate();
        byte[] packageBytes = OfficeInvalidFile.ReadLimited("security",
            () => OfficeStreamReader.ReadAllBytes(source, options.Inspection.MaxPackageBytes), nameof(options.Inspection.MaxPackageBytes));
        return Validate(packageBytes, securityProvider, options);
    }

    /// <summary>Validates encoded OPC package bytes through a caller provider.</summary>
    public static OfficePackageSignatureValidationReport Validate(
        byte[] packageBytes,
        IOfficeSecurityProvider securityProvider,
        OfficePackageSignatureValidationOptions? options = null) {
        ArgumentNullException.ThrowIfNull(packageBytes);
        ArgumentNullException.ThrowIfNull(securityProvider);
        options ??= new OfficePackageSignatureValidationOptions();
        options.Inspection.VerifyDigests = true;
        options.Validate();
        if (packageBytes.LongLength > options.Inspection.MaxPackageBytes) {
            throw new OfficeLimitExceededException("security", "MaxPackageBytes", options.Inspection.MaxPackageBytes, message: "The OPC package exceeds the configured byte limit.");
        }

        using var archive = new OfficePackageSignatureArchive(
            packageBytes,
            options.Inspection.MaxPackageParts,
            options.Inspection.MaxPartBytes,
            securityProvider);
        OfficePackageSignatureInfo info = Inspect(archive, options.Inspection);
        var results = new List<OfficePackageSignaturePartValidationResult>(info.SignatureParts.Count);
        var findings = new List<string>(info.Findings);
        var timestampBudget = new TimestampValidationBudget(options.MaxTimestampTokens, options.MaxTimestampBytes);

        foreach (OfficePackageSignaturePartInfo part in info.SignatureParts) {
            OfficePackageSignaturePartValidationResult result = ValidatePart(
                part, securityProvider, options, timestampBudget);
            results.Add(result);
            findings.AddRange(result.Findings.Select(finding => finding.Message));
        }

        if (!info.HasSignatures) findings.Add("No OPC package signatures were found.");
        return new OfficePackageSignatureValidationReport(
            info,
            results,
            findings.Distinct(StringComparer.Ordinal).ToArray());
    }

    private static OfficePackageSignatureInfo Inspect(
        OfficePackageSignatureArchive archive,
        OfficePackageSignatureInspectionOptions options) {
        var findings = new List<string>();
        OriginDiscovery origins = ReadOrigins(archive, options, findings);
        string? originUri = origins.FirstOriginUri;
        bool hasOrigin = origins.ExistingPartCount > 0;
        long totalDigestBytes = 0;
        ApplicationMetadataDiscovery applicationMetadata = ReadApplicationSignatureMetadata(
            archive, options, findings, ref totalDigestBytes);
        bool hasApplicationMetadata = applicationMetadata.HasMetadata;
        var contentTypeSignatureUris = new HashSet<string>(archive.PartUris
            .Where(uri => archive.TryGetContentType(uri, out string contentType) &&
                string.Equals(contentType, SignatureContentType, StringComparison.OrdinalIgnoreCase)),
            StringComparer.OrdinalIgnoreCase);
        HashSet<string> relationshipSignatureUris = ReadSignatureRelationships(
            archive, origins, options, findings);
        string[] signatureUris = contentTypeSignatureUris
            .Concat(relationshipSignatureUris)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .OrderBy(uri => uri, StringComparer.OrdinalIgnoreCase)
            .ToArray();

        bool exceedsSignaturePartLimit = signatureUris.Length > options.MaxSignatureParts;
        bool signatureDiscoveryComplete = applicationMetadata.IsComplete && !exceedsSignaturePartLimit;
        if (exceedsSignaturePartLimit) {
            findings.Add("The package contains more XML signature parts than the configured limit.");
            signatureUris = signatureUris.Take(options.MaxSignatureParts).ToArray();
        }
        if (originUri != null && !hasOrigin) findings.Add("The signature-origin relationship targets a missing part.");
        if (hasOrigin && signatureUris.Length == 0) findings.Add("A signature-origin part exists without XML signature parts.");
        foreach (string orphan in contentTypeSignatureUris.Where(uri => !relationshipSignatureUris.Contains(uri))) {
            findings.Add("XML signature part " + orphan + " is not reachable from the unique package signature origin.");
        }
        foreach (string related in relationshipSignatureUris.Where(uri => !contentTypeSignatureUris.Contains(uri))) {
            findings.Add("Signature relationship target " + related + " does not declare the OPC XML-signature content type.");
        }

        var parts = new List<OfficePackageSignaturePartInfo>(signatureUris.Length);
        string? onlySignaturePart = options.OnlySignaturePartUri == null
            ? null
            : OfficePackageSignatureArchive.NormalizePartUri(options.OnlySignaturePartUri);
        foreach (string signatureUri in signatureUris) {
            if (onlySignaturePart != null &&
                !string.Equals(OfficePackageSignatureArchive.NormalizePartUri(signatureUri), onlySignaturePart, StringComparison.OrdinalIgnoreCase)) {
                continue;
            }
            bool reachable = origins.RelationshipCount == 1 && origins.ExistingPartCount == 1 &&
                relationshipSignatureUris.Contains(signatureUri) && contentTypeSignatureUris.Contains(signatureUri);
            parts.Add(InspectPart(archive, signatureUri, reachable, options, ref totalDigestBytes));
        }
        return new OfficePackageSignatureInfo(origins.RelationshipCount, origins.ExistingPartCount,
            originUri, hasApplicationMetadata, signatureDiscoveryComplete, parts, findings, totalDigestBytes);
    }

    private static OfficePackageSignaturePartInfo InspectPart(
        OfficePackageSignatureArchive archive,
        string signatureUri,
        bool isReachableFromOrigin,
        OfficePackageSignatureInspectionOptions options,
        ref long totalDigestBytes) {
        long length = 0;
        try {
            if (archive.TryGetPartLength(signatureUri, out length) &&
                length > options.MaxTotalDigestBytes - totalDigestBytes) {
                throw new OfficeLimitExceededException("security", "MaxTotalDigestBytes", options.MaxTotalDigestBytes, message: "OPC package signature inspection exceeds the configured aggregate limit.");
            }
            byte[] bytes = archive.ReadPart(signatureUri, options.MaxSignatureBytes, nameof(options.MaxSignatureBytes));
            ReserveInspectionBytes(ref totalDigestBytes, bytes.LongLength, options.MaxTotalDigestBytes);
            XDocument document = LoadXml(bytes);
            XElement? signature = document.Root;
            if (signature == null || signature.Name != DigitalSignatureNamespace + "Signature") {
                throw new InvalidDataException("The XML signature part does not have a ds:Signature root element.");
            }

            string? signatureMethod = (string?)signature
                .Descendants(DigitalSignatureNamespace + "SignatureMethod")
                .FirstOrDefault()?.Attribute("Algorithm");
            OfficeXmlSignatureBinding.AuthenticatedContent authenticated = OfficeXmlSignatureBinding.Resolve(
                signature, DigitalSignatureNamespace + "Manifest", options.MaxSignedReferences, nameof(options.MaxSignedReferences),
                requirePayload: false);
            XElement[] manifestReferences = authenticated.SignedInfoReferences
                .Where(reference => OfficePackageSignatureArchive.NormalizeReferencePartUri(
                    (string?)reference.Attribute("URI")) != null)
                .Concat(authenticated.Payloads.SelectMany(manifest =>
                    manifest.Elements(DigitalSignatureNamespace + "Reference")))
                .Distinct()
                .ToArray();

            var references = new List<OfficePackageSignatureReferenceInfo>(manifestReferences.Length);
            foreach (XElement reference in manifestReferences) {
                string? uri = ((string?)reference.Attribute("URI"))?.Trim();
                string? target = OfficePackageSignatureArchive.NormalizeReferencePartUri(uri);
                bool? exists = target == null ? null : archive.ContainsPart(target);
                string? digestMethod = (string?)reference
                    .Element(DigitalSignatureNamespace + "DigestMethod")?.Attribute("Algorithm");
                string? digestValue = reference.Element(DigitalSignatureNamespace + "DigestValue")?.Value.Trim();
                string[] transforms = reference
                    .Element(DigitalSignatureNamespace + "Transforms")?
                    .Elements(DigitalSignatureNamespace + "Transform")
                    .Select(transform => ((string?)transform.Attribute("Algorithm"))?.Trim())
                    .Where(algorithm => !string.IsNullOrWhiteSpace(algorithm))
                    .Select(algorithm => algorithm!)
                    .ToArray() ?? Array.Empty<string>();
                OfficePackageDigestResult digest = options.VerifyDigests
                    ? archive.VerifyReference(
                        reference,
                        options.MaxPartBytes,
                        options.MaxTotalDigestBytes - totalDigestBytes)
                    : OfficePackageDigestResult.NotChecked("Digest verification was not requested.");
                ReserveInspectionBytes(ref totalDigestBytes, digest.DigestWorkBytes, options.MaxTotalDigestBytes);
                references.Add(new OfficePackageSignatureReferenceInfo(
                    uri, digestMethod, digestValue, target, exists, transforms, digest.Status, digest.Detail));
            }

            OfficePackageSignatureTimestampInfo[] timestamps = ReadTimestamps(signature);
            var subjects = signature.Descendants(DigitalSignatureNamespace + "X509SubjectName")
                .Select(element => element.Value.Trim())
                .Where(value => value.Length > 0)
                .Distinct(StringComparer.Ordinal)
                .ToList();
            var certificateBudget = new OfficePackageCertificateByteBudget(options.MaxTotalCertificateBytes);
            var certificates = new List<byte[]>(ReadCertificates(signature, options, certificateBudget));
            certificates.AddRange(ReadRelatedCertificates(
                archive, signatureUri, options, certificateBudget));
            if (certificates.Count > options.MaxCertificates) {
                throw new OfficeLimitExceededException("security", "MaxCertificates", options.MaxCertificates, message: "The XML signature contains more certificates than the configured limit.");
            }
            foreach (byte[] encoded in certificates) {
                try {
                    using X509Certificate2 certificate = OfficePackageCertificateLoader.Load(encoded);
                    if (!string.IsNullOrWhiteSpace(certificate.Subject)) subjects.Add(certificate.Subject);
                } catch (System.Security.Cryptography.CryptographicException exception) {
                    throw new InvalidDataException("A signature certificate could not be parsed.", exception);
                }
            }
            return new OfficePackageSignaturePartInfo(
                signatureUri, length, isReachableFromOrigin, signatureMethod, references, timestamps,
                subjects.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(), certificates.ToArray(), null, bytes);
        } catch (OfficePackageSignatureResourceLimitException exception) {
            DebitFailedDigestWork(ref totalDigestBytes, exception.ConsumedBytes, options.MaxTotalDigestBytes);
            return new OfficePackageSignaturePartInfo(
                signatureUri, length, isReachableFromOrigin, null, Array.Empty<OfficePackageSignatureReferenceInfo>(),
                Array.Empty<OfficePackageSignatureTimestampInfo>(), Array.Empty<string>(), Array.Empty<byte[]>(), exception.Message);
        } catch (Exception exception) when (exception is IOException or InvalidDataException or XmlException or FormatException or OverflowException) {
            return new OfficePackageSignaturePartInfo(
                signatureUri, length, isReachableFromOrigin, null, Array.Empty<OfficePackageSignatureReferenceInfo>(),
                Array.Empty<OfficePackageSignatureTimestampInfo>(), Array.Empty<string>(), Array.Empty<byte[]>(), exception.Message);
        }
    }

    private static void ReserveInspectionBytes(ref long totalBytes, long bytes, long maximumBytes) {
        if (bytes < 0 || totalBytes > maximumBytes - bytes) {
            throw new OfficeLimitExceededException("security", "MaxTotalDigestBytes", maximumBytes, message: "OPC package signature inspection exceeds the configured aggregate limit.");
        }
        totalBytes += bytes;
    }

    private static void DebitFailedDigestWork(ref long totalBytes, long bytes, long maximumBytes) {
        if (bytes <= 0) return;
        if (bytes >= maximumBytes || totalBytes > maximumBytes - bytes) {
            totalBytes = maximumBytes;
            return;
        }
        totalBytes += bytes;
    }

    private static OfficePackageSignatureTimestampInfo[] ReadTimestamps(XElement signature) {
        XNamespace packageSignature = "http://schemas.openxmlformats.org/package/2006/digital-signature";
        var timestamps = new List<OfficePackageSignatureTimestampInfo>();
        foreach (XElement element in signature.Descendants()) {
            if (element.Name == packageSignature + "SignatureTime") {
                timestamps.Add(new OfficePackageSignatureTimestampInfo(
                    "SignatureTime",
                    element.Element(packageSignature + "Value")?.Value.Trim(),
                    element.Element(packageSignature + "Format")?.Value.Trim()));
                continue;
            }
            if (element.Name.LocalName == "SigningTime" &&
                element.Name.NamespaceName.StartsWith("http://uri.etsi.org/01903/", StringComparison.Ordinal)) {
                timestamps.Add(new OfficePackageSignatureTimestampInfo("SigningTime", element.Value.Trim(), null));
                continue;
            }
            if (element.Name.LocalName == "EncapsulatedTimeStamp" &&
                element.Name.NamespaceName.StartsWith("http://uri.etsi.org/01903/", StringComparison.Ordinal)) {
                timestamps.Add(new OfficePackageSignatureTimestampInfo("EncapsulatedTimeStamp", null, null));
            }
        }
        return timestamps.ToArray();
    }

    private static byte[][] ReadCertificates(
        XElement signature,
        OfficePackageSignatureInspectionOptions options,
        OfficePackageCertificateByteBudget certificateBudget) {
        var certificates = new List<byte[]>();
        // Only KeyInfo carries signer certificates; X509Certificate elements in signed Object content are business data.
        foreach (XElement element in signature.Elements(DigitalSignatureNamespace + "KeyInfo").Descendants(DigitalSignatureNamespace + "X509Certificate")) {
            if (certificates.Count >= options.MaxCertificates) {
                throw new OfficeLimitExceededException("security", "MaxCertificates", options.MaxCertificates, message: "The XML signature contains more certificates than the configured limit.");
            }
            string value = element.Value.Trim();
            if (OfficePackageBase64.ExceedsDecodedByteLimit(value, options.MaxCertificateBytes)) {
                throw new OfficeLimitExceededException("security", "MaxCertificateBytes", options.MaxCertificateBytes, message: "An embedded signer certificate exceeds the configured byte limit.");
            }
            byte[] encoded = OfficeBase64.FromBase64String(value);
            if (encoded.LongLength > options.MaxCertificateBytes) {
                throw new OfficeLimitExceededException("security", "MaxCertificateBytes", options.MaxCertificateBytes, message: "An embedded signer certificate exceeds the configured byte limit.");
            }
            certificateBudget.Reserve(encoded.LongLength);
            certificates.Add(encoded);
        }
        return certificates.ToArray();
    }

    private static IReadOnlyList<byte[]> ReadRelatedCertificates(
        OfficePackageSignatureArchive archive,
        string signatureUri,
        OfficePackageSignatureInspectionOptions options,
        OfficePackageCertificateByteBudget certificateBudget) {
        const string certificateRelationshipType =
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/certificate";
        string relationshipsUri = GetRelationshipPartUri(signatureUri);
        if (!archive.ContainsPart(relationshipsUri)) return Array.Empty<byte[]>();
        XNamespace relationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
        XDocument relationships = LoadXml(archive.ReadPart(relationshipsUri, options.MaxSignatureBytes, nameof(options.MaxSignatureBytes)));
        XElement? root = relationships.Root;
        if (root?.Name != relationshipsNamespace + "Relationships") {
            throw new InvalidDataException("The XML signature relationships part has an invalid root element.");
        }
        XElement[] declarations = root.Elements(relationshipsNamespace + "Relationship")
            .Where(element => string.Equals((string?)element.Attribute("Type"),
                certificateRelationshipType, StringComparison.Ordinal))
            .Take(options.MaxCertificates + 1)
            .ToArray();
        if (declarations.Length > options.MaxCertificates) {
            throw new OfficeLimitExceededException("security", "MaxCertificates", options.MaxCertificates, message: "The XML signature has more related certificates than the configured limit.");
        }
        var certificates = new List<byte[]>(declarations.Length);
        foreach (XElement relationship in declarations) {
            if (string.Equals((string?)relationship.Attribute("TargetMode"), "External",
                    StringComparison.OrdinalIgnoreCase)) {
                throw new InvalidDataException("An external signature-certificate relationship was rejected.");
            }
            string? target = (string?)relationship.Attribute("Target");
            if (string.IsNullOrWhiteSpace(target)) {
                throw new InvalidDataException("A signature-certificate relationship has no target.");
            }
            string certificateUri = ResolveRelationshipTarget(signatureUri, target!);
            byte[] encoded = archive.ReadPart(certificateUri, options.MaxCertificateBytes, nameof(options.MaxCertificateBytes));
            certificateBudget.Reserve(encoded.LongLength);
            certificates.Add(encoded);
        }
        return certificates;
    }

    private static HashSet<string> ReadSignatureRelationships(
        OfficePackageSignatureArchive archive,
        OriginDiscovery origins,
        OfficePackageSignatureInspectionOptions options,
        ICollection<string> findings) {
        var signatureUris = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (origins.RelationshipCount != 1 || origins.ExistingPartUris.Count != 1) {
            if (origins.RelationshipCount > 0) {
                findings.Add("A valid signature chain requires exactly one internal root signature-origin relationship and one existing origin part.");
            }
            return signatureUris;
        }

        string originUri = origins.ExistingPartUris[0];
        string relationshipsUri = GetRelationshipPartUri(originUri);
        if (!archive.ContainsPart(relationshipsUri)) {
            findings.Add("The signature-origin part does not have a relationships part.");
            return signatureUris;
        }
        try {
            XNamespace relationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
            XDocument relationships = LoadXml(archive.ReadPart(relationshipsUri, options.MaxSignatureBytes, nameof(options.MaxSignatureBytes)));
            XElement? root = relationships.Root;
            if (root?.Name != relationshipsNamespace + "Relationships") {
                throw new InvalidDataException("The signature-origin relationships part has an invalid root element.");
            }
            XElement[] declarations = root.Elements(relationshipsNamespace + "Relationship")
                .Where(element => string.Equals((string?)element.Attribute("Type"),
                    SignatureRelationshipType, StringComparison.Ordinal))
                .Take(options.MaxSignatureParts + 1)
                .ToArray();
            if (declarations.Length > options.MaxSignatureParts) {
                throw new OfficeLimitExceededException("security", "MaxSignatureParts", options.MaxSignatureParts, message: "The signature origin exceeds the configured signature-relationship limit.");
            }
            foreach (XElement relationship in declarations) {
                if (string.Equals((string?)relationship.Attribute("TargetMode"), "External",
                        StringComparison.OrdinalIgnoreCase)) {
                    findings.Add("An external signature relationship was rejected.");
                    continue;
                }
                string? target = (string?)relationship.Attribute("Target");
                if (string.IsNullOrWhiteSpace(target)) {
                    findings.Add("A signature relationship has no target.");
                    continue;
                }
                string resolved = ResolveRelationshipTarget(originUri, target!);
                if (!archive.ContainsPart(resolved)) {
                    findings.Add("A signature relationship targets missing part " + resolved + ".");
                    continue;
                }
                if (!signatureUris.Add(resolved)) {
                    findings.Add("The signature origin contains duplicate relationships to " + resolved + ".");
                }
            }
        } catch (Exception exception) when (exception is IOException or InvalidDataException or XmlException or UriFormatException) {
            findings.Add("The signature-origin relationships part could not be parsed: " + exception.Message);
            signatureUris.Clear();
        }
        return signatureUris;
    }

    private static string GetRelationshipPartUri(string sourcePartUri) =>
        global::OfficeIMO.Core.Internal.OpenXml.OfficeOpcPartNames.GetRelationshipsPartName(OfficePackageSignatureArchive.NormalizePartUri(sourcePartUri));

    private static string ResolveRelationshipTarget(string sourcePartUri, string target) {
        if (target.IndexOf('#') >= 0 || target.IndexOf('?') >= 0) {
            throw new InvalidDataException("A package signature relationship target cannot contain a query or fragment.");
        }
        var source = new Uri("http://officeimo.package" +
            OfficePackageSignatureArchive.NormalizePartUri(sourcePartUri), UriKind.Absolute);
        var resolved = new Uri(source, target);
        if (!string.Equals(resolved.Scheme, source.Scheme, StringComparison.Ordinal) ||
            !string.Equals(resolved.Host, source.Host, StringComparison.Ordinal)) {
            throw new InvalidDataException("A package signature relationship target leaves the package namespace.");
        }
        // ZIP entry names retain the escaped OPC part-name representation. AbsolutePath has
        // already resolved dot segments while preserving that representation, so decoding it
        // here would make legal names such as app%20custom.xml impossible to look up.
        return OfficePackageSignatureArchive.NormalizePartUri(resolved.AbsolutePath);
    }

    private static OriginDiscovery ReadOrigins(
        OfficePackageSignatureArchive archive,
        OfficePackageSignatureInspectionOptions options,
        ICollection<string> findings) {
        const string rootRelationships = "/_rels/.rels";
        if (!archive.ContainsPart(rootRelationships)) return new OriginDiscovery(0, Array.Empty<string>(), null);
        try {
            XDocument relationships = LoadXml(archive.ReadPart(rootRelationships, options.MaxSignatureBytes, nameof(options.MaxSignatureBytes)));
            XNamespace relationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
            XElement? root = relationships.Root;
            if (root == null || root.Name != relationshipsNamespace + "Relationships") {
                throw new InvalidDataException("The package root relationships part has an invalid root element.");
            }
            XElement[] declarations = root.Elements(relationshipsNamespace + "Relationship")
                .Where(element => string.Equals((string?)element.Attribute("Type"),
                    OriginRelationshipType, StringComparison.Ordinal))
                .Take(options.MaxPackageParts + 1)
                .ToArray();
            if (declarations.Length > options.MaxPackageParts) {
                throw new OfficeLimitExceededException("security", "MaxPackageParts", options.MaxPackageParts, message: "The root relationship part exceeds the configured relationship limit.");
            }
            if (declarations.Length > 1) findings.Add("The package declares more than one signature-origin relationship.");
            var partUris = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (XElement relationship in declarations) {
                if (string.Equals((string?)relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) {
                    findings.Add("A signature-origin relationship is external and was rejected.");
                    continue;
                }
                string? target = (string?)relationship.Attribute("Target");
                if (!string.IsNullOrWhiteSpace(target)) {
                    try {
                        partUris.Add(ResolveRelationshipTarget("/", target!));
                    } catch (Exception exception) when (exception is InvalidDataException or UriFormatException) {
                        findings.Add("A signature-origin relationship target is invalid: " + exception.Message);
                    }
                }
            }
            string? first = partUris.OrderBy(uri => uri, StringComparer.OrdinalIgnoreCase).FirstOrDefault();
            string[] existing = partUris.Where(archive.ContainsPart)
                .OrderBy(uri => uri, StringComparer.OrdinalIgnoreCase).ToArray();
            return new OriginDiscovery(declarations.Length, existing, first);
        } catch (Exception exception) when (exception is IOException or InvalidDataException or XmlException or UriFormatException) {
            findings.Add("The root relationship part could not be parsed: " + exception.Message);
            return new OriginDiscovery(0, Array.Empty<string>(), null);
        }
    }

    private readonly struct OriginDiscovery {
        internal OriginDiscovery(int relationshipCount, IReadOnlyList<string> existingPartUris, string? firstOriginUri) {
            RelationshipCount = relationshipCount;
            ExistingPartUris = existingPartUris;
            FirstOriginUri = firstOriginUri;
        }
        internal int RelationshipCount { get; }
        internal IReadOnlyList<string> ExistingPartUris { get; }
        internal int ExistingPartCount => ExistingPartUris.Count;
        internal string? FirstOriginUri { get; }
    }

    private static ApplicationMetadataDiscovery ReadApplicationSignatureMetadata(
        OfficePackageSignatureArchive archive,
        OfficePackageSignatureInspectionOptions options,
        ICollection<string> findings,
        ref long totalInspectionBytes) {
        const string conventionalProperties = "/docProps/app.xml";
        ApplicationMetadataDiscovery conventional = ReadApplicationSignatureMetadataPart(
            archive, conventionalProperties, options, findings, ref totalInspectionBytes, requireContentType: false);
        if (!conventional.IsComplete) return conventional;

        const string rootRelationships = "/_rels/.rels";
        if (!archive.ContainsPart(rootRelationships)) return conventional;
        try {
            byte[] relationshipBytes = ReadInspectionPart(
                archive, rootRelationships, options.MaxSignatureBytes, options.MaxTotalDigestBytes, ref totalInspectionBytes);
            XDocument relationships = LoadXml(relationshipBytes);
            XNamespace relationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
            XElement? root = relationships.Root;
            if (root == null || root.Name != relationshipsNamespace + "Relationships") {
                throw new InvalidDataException("The package root relationships part has an invalid root element.");
            }
            XElement[] declarations = root.Elements(relationshipsNamespace + "Relationship")
                .Where(element => string.Equals(
                    (string?)element.Attribute("Type"),
                    ExtendedPropertiesRelationshipType,
                    StringComparison.Ordinal))
                .Take(options.MaxPackageParts + 1)
                .ToArray();
            if (declarations.Length > options.MaxPackageParts) {
                throw new OfficeLimitExceededException("security", "MaxPackageParts", options.MaxPackageParts, message: "The root relationship part exceeds the configured relationship limit.");
            }
            var inspectedTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { conventionalProperties };
            foreach (XElement declaration in declarations) {
                if (string.Equals((string?)declaration.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string? target = (string?)declaration.Attribute("Target");
                if (string.IsNullOrWhiteSpace(target)) continue;
                try {
                    string partUri = ResolveRelationshipTarget("/", target!);
                    if (!archive.ContainsPart(partUri) || !inspectedTargets.Add(partUri)) continue;
                    if (!archive.TryGetContentType(partUri, out string contentType) ||
                        !string.Equals(contentType, ExtendedPropertiesContentType, StringComparison.OrdinalIgnoreCase)) {
                        findings.Add("An extended-properties relationship target has an unexpected OPC content type.");
                        continue;
                    }
                    ApplicationMetadataDiscovery discovered = ReadApplicationSignatureMetadataPart(
                        archive, partUri, options, findings, ref totalInspectionBytes);
                    if (discovered.HasMetadata || !discovered.IsComplete) {
                        return new ApplicationMetadataDiscovery(
                            conventional.HasMetadata || discovered.HasMetadata,
                            conventional.IsComplete && discovered.IsComplete);
                    }
                } catch (OfficePackageSignatureResourceLimitException exception) {
                    findings.Add("Extended application properties inspection stopped at a resource limit: " + exception.Message);
                    return new ApplicationMetadataDiscovery(conventional.HasMetadata, false);
                } catch (Exception exception) when (
                    (exception is IOException or InvalidDataException or XmlException or UriFormatException)) {
                    findings.Add("An extended application properties target could not be parsed: " + exception.Message);
                }
            }
            return conventional;
        } catch (OfficePackageSignatureResourceLimitException exception) {
            findings.Add("Extended application properties inspection stopped at a resource limit: " + exception.Message);
            return new ApplicationMetadataDiscovery(conventional.HasMetadata, false);
        } catch (Exception exception) when (
            (exception is IOException or InvalidDataException or XmlException or UriFormatException)) {
            findings.Add("Extended application properties could not be parsed: " + exception.Message);
            return new ApplicationMetadataDiscovery(conventional.HasMetadata, false);
        }
    }

    private static ApplicationMetadataDiscovery ReadApplicationSignatureMetadataPart(
        OfficePackageSignatureArchive archive,
        string partUri,
        OfficePackageSignatureInspectionOptions options,
        ICollection<string> findings,
        ref long totalInspectionBytes,
        bool requireContentType = true) {
        if (!archive.ContainsPart(partUri)) return new ApplicationMetadataDiscovery(false, true);
        try {
            if (!archive.TryGetContentType(partUri, out string contentType) ||
                !string.Equals(contentType, ExtendedPropertiesContentType, StringComparison.OrdinalIgnoreCase)) {
                findings.Add("An extended-properties part has an unexpected OPC content type.");
                if (requireContentType) return new ApplicationMetadataDiscovery(false, true);
            }
            byte[] propertyBytes = ReadInspectionPart(
                archive, partUri, options.MaxSignatureBytes, options.MaxTotalDigestBytes, ref totalInspectionBytes);
            // System.IO.Packaging can emit an owned but empty extended-properties part
            // (notably for newly created Visio packages). It carries no signature
            // metadata, but it is not an incomplete XML discovery.
            if (propertyBytes.Length == 0) return new ApplicationMetadataDiscovery(false, true);
            XDocument properties = LoadXml(propertyBytes);
            XNamespace extendedProperties = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
            bool hasMetadata = properties.Root?.Name == extendedProperties + "Properties" &&
                properties.Root.Elements(extendedProperties + "DigSig").Any();
            return new ApplicationMetadataDiscovery(hasMetadata, true);
        } catch (OfficePackageSignatureResourceLimitException exception) {
            findings.Add("Extended application properties inspection stopped at a resource limit: " + exception.Message);
            return new ApplicationMetadataDiscovery(false, false);
        } catch (Exception exception) when (
            exception is IOException or InvalidDataException or XmlException or UriFormatException) {
            findings.Add("An extended application properties target could not be parsed: " + exception.Message);
            return new ApplicationMetadataDiscovery(false, false);
        }
    }

    private readonly struct ApplicationMetadataDiscovery {
        internal ApplicationMetadataDiscovery(bool hasMetadata, bool isComplete) {
            HasMetadata = hasMetadata;
            IsComplete = isComplete;
        }

        internal bool HasMetadata { get; }
        internal bool IsComplete { get; }
    }

    private static byte[] ReadInspectionPart(
        OfficePackageSignatureArchive archive,
        string partUri,
        long maximumPartBytes,
        long maximumTotalBytes,
        ref long totalBytes) {
        if (archive.TryGetPartLength(partUri, out long declaredLength) &&
            declaredLength > maximumTotalBytes - totalBytes) {
            throw new OfficePackageSignatureResourceLimitException(
                "OPC package signature inspection exceeds the configured aggregate limit.");
        }
        if (archive.TryGetPartLength(partUri, out declaredLength) && declaredLength > maximumPartBytes) {
            throw new OfficePackageSignatureResourceLimitException(
                "The OPC package signature inspection part exceeds the configured part limit.");
        }
        byte[] bytes = archive.ReadPart(partUri, maximumPartBytes);
        ReserveInspectionBytes(ref totalBytes, bytes.LongLength, maximumTotalBytes);
        return bytes;
    }

    private static XDocument LoadXml(byte[] bytes) {
        using var stream = new MemoryStream(bytes, writable: false);
        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = Math.Max(1, bytes.LongLength)
        };
        using XmlReader reader = XmlReader.Create(stream, settings);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    private static byte[] ReadPackage(string filePath, OfficePackageSignatureInspectionOptions options) {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        options.Validate();
        string fullPath = Path.GetFullPath(filePath);
        var info = new FileInfo(fullPath);
        if (!info.Exists) throw new FileNotFoundException("The package file does not exist.", fullPath);
        if (info.Length > options.MaxPackageBytes) throw new OfficeLimitExceededException("security", "MaxPackageBytes", options.MaxPackageBytes, message: "The OPC package exceeds the configured byte limit.");
        return File.ReadAllBytes(fullPath);
    }

    private static OfficePackageSignatureValidationState Map(SecurityValidationStatus status) => status switch {
        SecurityValidationStatus.Valid => OfficePackageSignatureValidationState.Passed,
        SecurityValidationStatus.Invalid => OfficePackageSignatureValidationState.Failed,
        SecurityValidationStatus.NotPerformed => OfficePackageSignatureValidationState.NotChecked,
        _ => OfficePackageSignatureValidationState.Unsupported
    };
}
