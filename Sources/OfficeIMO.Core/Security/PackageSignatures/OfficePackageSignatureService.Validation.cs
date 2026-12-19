using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Security;

internal static partial class OfficePackageSignatureService {
    private static readonly HashSet<string> XadesNamespaces = new(StringComparer.Ordinal) {
        "http://uri.etsi.org/01903/v1.1.1#",
        "http://uri.etsi.org/01903/v1.2.2#",
        "http://uri.etsi.org/01903/v1.3.2#",
        "http://uri.etsi.org/01903/v1.4.1#"
    };

    private static OfficePackageSignaturePartValidationResult ValidatePart(
        OfficePackageSignaturePartInfo part,
        IOfficeSecurityProvider provider,
        OfficePackageSignatureValidationOptions options,
        TimestampValidationBudget timestampBudget) {
        var findings = new List<SecurityFinding>();
        var timestamps = new List<Rfc3161TimestampVerificationResult>();
        bool revocationRequired = IsRevocationRequired(options);
        if (part.HasParseError) {
            findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Error,
                "OpcSignatureMalformed", part.ParseError ?? "The XML signature part is malformed."));
            return Result(part, OfficePackageSignatureValidationState.Failed,
                OfficePackageSignatureValidationState.NotChecked, OfficePackageSignatureValidationState.NotChecked,
                OfficePackageSignatureValidationState.NotChecked, options, revocationRequired, null, timestamps, findings);
        }

        var certificates = new List<X509Certificate2>();
        try {
            foreach (byte[] encoded in part.CertificateBytes) certificates.Add(OfficePackageCertificateLoader.Load(encoded));
            AddCallerCertificateCandidates(options, certificates);
            if (certificates.Count == 0) {
                findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Error,
                    "OpcSignerCertificateMissing", "No embedded, related, or caller-supplied X.509 signer certificate was found."));
                return Result(part, OfficePackageSignatureValidationState.Failed,
                    OfficePackageSignatureValidationState.NotPresent, OfficePackageSignatureValidationState.NotPresent,
                    OfficePackageSignatureValidationState.NotChecked, options, revocationRequired, null, timestamps, findings);
            }

            byte[] signatureXml = part.SignatureBytes;
            if (signatureXml.Length == 0) {
                throw new InvalidDataException("The inspected XML signature bytes are unavailable for bounded validation.");
            }
            var request = new XmlDigitalSignatureVerificationRequest(signatureXml, certificates) {
                MaxSignatureBytes = options.Inspection.MaxSignatureBytes,
                MaxReferences = options.Inspection.MaxSignedReferences,
                MaxTotalDigestWorkBytes = options.Inspection.MaxTotalDigestBytes
            };
            XmlDigitalSignatureVerificationResult xml = provider.VerifyXmlSignature(request);
            findings.AddRange(xml.Findings);
            OfficePackageSignatureValidationState crypto = Map(xml.Status);

            XmlDocument document = LoadSignatureXml(signatureXml, options.Inspection.MaxSignatureBytes);
            OfficePackageSignatureValidationState timestampStatus = ValidateTimestamps(
                document, part.Uri, provider, options, timestampBudget, timestamps, findings);

            if (xml.MatchingCertificates.Count == 0) {
                return Result(part, crypto,
                    OfficePackageSignatureValidationState.NotPresent, OfficePackageSignatureValidationState.NotPresent,
                    timestampStatus, options, revocationRequired, null, timestamps, findings);
            }
            if (!options.ValidateCertificateTrust) {
                return Result(part, crypto,
                    OfficePackageSignatureValidationState.NotChecked, OfficePackageSignatureValidationState.NotChecked,
                    timestampStatus, options, false, null, timestamps, findings);
            }

            CertificateTrustValidationResult trust = SelectSignerTrust(xml.MatchingCertificates, certificates,
                ResolveSignerCertificateValidation(options.CertificateValidation, timestamps), provider, revocationRequired);
            findings.AddRange(trust.Findings);
            return Result(part, crypto,
                Map(trust.Validation.ChainStatus), Map(trust.Validation.RevocationStatus),
                timestampStatus, options, revocationRequired, trust.Validation, timestamps, findings);
        } catch (Exception exception) when (exception is InvalidDataException or IOException or CryptographicException
            or NotSupportedException or XmlException or FormatException) {
            findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Error,
                "OpcSignatureValidationFailed", exception.Message));
            return Result(part, OfficePackageSignatureValidationState.Failed,
                OfficePackageSignatureValidationState.NotChecked, OfficePackageSignatureValidationState.NotChecked,
                OfficePackageSignatureValidationState.NotChecked, options, revocationRequired, null, timestamps, findings);
        } finally {
            foreach (X509Certificate2 certificate in certificates) certificate.Dispose();
        }
    }

    private static OfficePackageSignaturePartValidationResult Result(
        OfficePackageSignaturePartInfo part,
        OfficePackageSignatureValidationState cryptographicStatus,
        OfficePackageSignatureValidationState certificateStatus,
        OfficePackageSignatureValidationState revocationStatus,
        OfficePackageSignatureValidationState timestampStatus,
        OfficePackageSignatureValidationOptions options,
        bool revocationRequired,
        CertificateValidationResult? certificateValidation,
        IReadOnlyList<Rfc3161TimestampVerificationResult> timestamps,
        IReadOnlyList<SecurityFinding> findings) =>
        new(part, cryptographicStatus, certificateStatus, revocationStatus, timestampStatus,
            options.ValidateCertificateTrust, revocationRequired, certificateValidation,
            timestamps.ToArray(), findings.ToArray());

    private static bool IsRevocationRequired(OfficePackageSignatureValidationOptions options) =>
        options.ValidateCertificateTrust && options.CertificateValidation.RevocationMode != X509RevocationMode.NoCheck;

    private static void AddCallerCertificateCandidates(
        OfficePackageSignatureValidationOptions options,
        List<X509Certificate2> certificates) {
        var identities = new HashSet<string>(certificates.Select(GetCertificateIdentity), StringComparer.OrdinalIgnoreCase);
        long totalBytes = certificates.Sum(certificate => (long)certificate.RawData.Length);
        foreach (X509Certificate2 candidate in options.CertificateValidation.ExtraCertificates) {
            if (!identities.Add(GetCertificateIdentity(candidate))) continue;
            if (certificates.Count >= options.Inspection.MaxCertificates) {
                throw new OfficeLimitExceededException("security", "MaxCertificates", options.Inspection.MaxCertificates, message: "The XML signature exceeds the " + options.Inspection.MaxCertificates + " certificate limit.");
            }
            byte[] raw = candidate.RawData;
            if (raw.LongLength > options.Inspection.MaxCertificateBytes) {
                throw new OfficeLimitExceededException("security", "MaxCertificateBytes", options.Inspection.MaxCertificateBytes, message: "A caller-supplied signature certificate exceeds the " +
                    options.Inspection.MaxCertificateBytes + " byte limit.");
            }
            totalBytes += raw.LongLength;
            if (totalBytes > options.Inspection.MaxTotalCertificateBytes) {
                throw new OfficeLimitExceededException("security", "MaxTotalCertificateBytes", options.Inspection.MaxTotalCertificateBytes, message: "Signature certificates exceed the " +
                    options.Inspection.MaxTotalCertificateBytes + " byte aggregate limit.");
            }
            certificates.Add(OfficePackageCertificateLoader.Load(raw));
        }
    }

    private static string GetCertificateIdentity(X509Certificate2 certificate) =>
        certificate.Thumbprint ?? Convert.ToBase64String(certificate.RawData);

    private static CertificateTrustValidationResult SelectSignerTrust(
        IReadOnlyList<X509Certificate2> matchingSigners,
        IReadOnlyList<X509Certificate2> certificates,
        CertificateValidationOptions options,
        IOfficeSecurityProvider provider,
        bool revocationRequired) {
        CertificateTrustValidationResult? fallback = null;
        foreach (X509Certificate2 signer in matchingSigners) {
            CertificateTrustValidationResult trust = provider.ValidateCertificate(
                signer,
                certificates.Where(certificate => !certificate.RawData.SequenceEqual(signer.RawData)).ToArray(),
                options,
                CertificateValidationPurpose.DocumentSigning);
            fallback ??= trust;
            CertificateValidationResult validation = trust.Validation;
            if (validation.ChainStatus == SecurityValidationStatus.Valid &&
                validation.RevocationStatus != SecurityValidationStatus.Invalid &&
                (!revocationRequired || validation.RevocationStatus == SecurityValidationStatus.Valid)) {
                return trust;
            }
        }
        return fallback!;
    }

    /// <summary>
    /// Validates the signer at the earliest verified RFC 3161 time unless the caller fixed a verification time,
    /// so a certificate that expired after a trusted timestamp still validates.
    /// </summary>
    private static CertificateValidationOptions ResolveSignerCertificateValidation(
        CertificateValidationOptions source,
        IReadOnlyList<Rfc3161TimestampVerificationResult> timestamps) {
        DateTime? verificationTime = source.VerificationTime ?? timestamps
            .Where(result => result.Status == SecurityValidationStatus.Valid && result.Timestamp.HasValue)
            .Select(result => (DateTime?)result.Timestamp!.Value.UtcDateTime)
            .OrderBy(value => value)
            .FirstOrDefault();
        if (verificationTime == source.VerificationTime) return source;

        var result = new CertificateValidationOptions {
            ValidateChain = source.ValidateChain,
            RevocationMode = source.RevocationMode,
            RevocationFlag = source.RevocationFlag,
            VerificationFlags = source.VerificationFlags,
            DisableCertificateDownloads = source.DisableCertificateDownloads,
            VerificationTime = verificationTime,
            UrlRetrievalTimeout = source.UrlRetrievalTimeout,
            ChainEvaluator = source.ChainEvaluator
        };
        result.ExtraCertificates.AddRange(source.ExtraCertificates);
        return result;
    }

    private static OfficePackageSignatureValidationState ValidateTimestamps(
        XmlDocument document,
        string signaturePartUri,
        IOfficeSecurityProvider provider,
        OfficePackageSignatureValidationOptions options,
        TimestampValidationBudget budget,
        List<Rfc3161TimestampVerificationResult> results,
        List<SecurityFinding> findings) {
        if (!options.ValidateTimestamps) return OfficePackageSignatureValidationState.NotChecked;
        XmlElement? signatureElement = document.DocumentElement;
        XmlElement? signatureValue = signatureElement?.ChildNodes.OfType<XmlElement>().FirstOrDefault(element =>
            element.LocalName == "SignatureValue" && element.NamespaceURI == XmlDigitalSignatureAlgorithms.Namespace);
        IReadOnlyList<XmlElement> tokens = signatureElement == null
            ? Array.Empty<XmlElement>()
            : GetXadesTimestampTokens(signatureElement);
        if (tokens.Count == 0) {
            if (document.GetElementsByTagName("SignatureTime", "*").Count > 0 ||
                document.GetElementsByTagName("SigningTime", "*").Count > 0) {
                findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Information, "OpcClaimedSigningTimeNotTrusted",
                    "The signature in " + signaturePartUri + " claims a signing time but has no RFC 3161 timestamp-authority token."));
            }
            return OfficePackageSignatureValidationState.NotPresent;
        }
        if (signatureValue == null) {
            findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Error, "OpcTimestampValidationFailed",
                "The signature in " + signaturePartUri + " has timestamp tokens but no SignatureValue to bind them to."));
            return OfficePackageSignatureValidationState.Failed;
        }

        try {
            if (tokens.Count > options.MaxTimestampTokens) {
                throw new OfficeLimitExceededException("security", "MaxTimestampTokens", options.MaxTimestampTokens, message: "The XML signature exceeds the " + options.MaxTimestampTokens + " timestamp-token limit.");
            }
            bool unsupported = false;
            var timestampOptions = new CmsVerificationOptions {
                CertificateValidation = options.TimestampCertificateValidation,
                MaxTimestampTokenBytes = options.MaxTimestampBytes,
                MaxCertificates = options.Inspection.MaxCertificates
            };
            foreach (XmlElement token in tokens) {
                budget.ReserveToken();
                if (OfficePackageBase64.ExceedsDecodedByteLimit(token.InnerText, options.MaxTimestampBytes)) {
                    throw new OfficeLimitExceededException("security", "MaxTimestampBytes", options.MaxTimestampBytes, message: "An embedded RFC 3161 timestamp token exceeds the " + options.MaxTimestampBytes + " byte limit.");
                }
                byte[] encoded;
                try {
                    encoded = OfficeBase64.FromBase64String(token.InnerText);
                } catch (FormatException exception) {
                    findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Error, "OpcTimestampMalformed",
                        "An embedded RFC 3161 timestamp token is not valid base64: " + exception.Message));
                    return OfficePackageSignatureValidationState.Failed;
                }
                // Base64 length only bounds the decoded size to a multiple of three bytes; check the exact length.
                if (encoded.LongLength > options.MaxTimestampBytes) {
                    throw new OfficeLimitExceededException("security", "MaxTimestampBytes", options.MaxTimestampBytes, message: "An embedded RFC 3161 timestamp token exceeds the " + options.MaxTimestampBytes + " byte limit.");
                }
                budget.ReserveBytes(encoded.LongLength);
                byte[] timestampedData;
                try {
                    timestampedData = CanonicalizeTimestampedSignatureValue(signatureValue, token, provider, options.Inspection.MaxSignatureBytes);
                } catch (NotSupportedException exception) {
                    findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Warning, "OpcTimestampCanonicalizationUnsupported", exception.Message));
                    unsupported = true;
                    continue;
                } catch (FormatException exception) {
                    findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Error, "OpcTimestampMalformed", exception.Message));
                    return OfficePackageSignatureValidationState.Failed;
                }
                Rfc3161TimestampVerificationResult result;
                try {
                    result = provider.VerifyTimestamp(encoded, timestampedData, timestampOptions);
                } catch (NotSupportedException exception) {
                    findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Warning, "OpcTimestampVerificationUnsupported", exception.Message));
                    unsupported = true;
                    continue;
                }
                results.Add(result);
                findings.AddRange(result.Findings);
            }
            if (results.Any(result => result.Status == SecurityValidationStatus.Invalid)) return OfficePackageSignatureValidationState.Failed;
            if (unsupported || results.Any(result => result.Status != SecurityValidationStatus.Valid)) {
                return OfficePackageSignatureValidationState.Unsupported;
            }
            return OfficePackageSignatureValidationState.Passed;
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
            findings.Add(new SecurityFinding(OfficeDiagnosticSeverity.Error, "OpcTimestampResourceLimitExceeded",
                "Timestamp validation exceeds the configured resource limits: " + exception.Message));
            return OfficePackageSignatureValidationState.Failed;
        }
    }

    private static IReadOnlyList<XmlElement> GetXadesTimestampTokens(XmlElement signatureElement) {
        string signatureId = signatureElement.GetAttribute("Id");
        if (string.IsNullOrWhiteSpace(signatureId)) return Array.Empty<XmlElement>();
        string target = "#" + signatureId;
        return signatureElement.ChildNodes.OfType<XmlElement>()
            .Where(element => element.LocalName == "Object" && element.NamespaceURI == XmlDigitalSignatureAlgorithms.Namespace)
            .SelectMany(dataObject => dataObject.ChildNodes.OfType<XmlElement>())
            .Where(properties => properties.LocalName == "QualifyingProperties" &&
                XadesNamespaces.Contains(properties.NamespaceURI) &&
                string.Equals(properties.GetAttribute("Target"), target, StringComparison.Ordinal))
            .SelectMany(properties => Children(properties, "UnsignedProperties", properties.NamespaceURI))
            .SelectMany(unsigned => Children(unsigned, "UnsignedSignatureProperties", unsigned.NamespaceURI))
            .SelectMany(signatureProperties => Children(signatureProperties, "SignatureTimeStamp", signatureProperties.NamespaceURI))
            .SelectMany(timeStamp => Children(timeStamp, "EncapsulatedTimeStamp", timeStamp.NamespaceURI))
            .ToArray();

        static IEnumerable<XmlElement> Children(XmlElement parent, string localName, string namespaceUri) =>
            parent.ChildNodes.OfType<XmlElement>().Where(element =>
                element.LocalName == localName && element.NamespaceURI == namespaceUri);
    }

    private static byte[] CanonicalizeTimestampedSignatureValue(
        XmlElement signatureValue,
        XmlElement tokenElement,
        IOfficeSecurityProvider provider,
        long maxOutputBytes) {
        XmlElement? timestampProperty = tokenElement;
        while (timestampProperty != null && !timestampProperty.LocalName.Equals("SignatureTimeStamp", StringComparison.Ordinal)) {
            timestampProperty = timestampProperty.ParentNode as XmlElement;
        }
        XmlElement? canonicalizationMethod = timestampProperty?.ChildNodes.OfType<XmlElement>().FirstOrDefault(element =>
            element.LocalName.Equals("CanonicalizationMethod", StringComparison.Ordinal) &&
            element.NamespaceURI == XmlDigitalSignatureAlgorithms.Namespace);
        string algorithm = XmlDigitalSignatureAlgorithms.CanonicalXml;
        if (canonicalizationMethod != null) {
            algorithm = canonicalizationMethod.GetAttribute("Algorithm");
            if (string.IsNullOrWhiteSpace(algorithm)) {
                throw new FormatException("A timestamp CanonicalizationMethod has no Algorithm.");
            }
        }
        string? inclusiveNamespacesPrefixList = canonicalizationMethod?.ChildNodes.OfType<XmlElement>().FirstOrDefault(element =>
                element.LocalName.Equals("InclusiveNamespaces", StringComparison.Ordinal) &&
                element.NamespaceURI == XmlDigitalSignatureAlgorithms.ExclusiveCanonicalXml)?
            .GetAttribute("PrefixList");

        // Canonicalize SignatureValue as it sits in the signature: carry the in-scope namespace declarations and,
        // for inclusive canonicalization, the inherited xml:* attributes onto the detached copy.
        var input = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
        XmlElement imported = (XmlElement)input.ImportNode(signatureValue, deep: true);
        var namespaceNames = new HashSet<string>(StringComparer.Ordinal);
        var inheritedXmlAttributeNames = new HashSet<string>(StringComparer.Ordinal);
        bool includeInheritedXmlAttributes =
            algorithm == XmlDigitalSignatureAlgorithms.CanonicalXml ||
            algorithm == XmlDigitalSignatureAlgorithms.CanonicalXmlWithComments;
        for (XmlElement? ancestor = signatureValue; ancestor != null; ancestor = ancestor.ParentNode as XmlElement) {
            foreach (XmlAttribute attribute in ancestor.Attributes) {
                if (attribute.Prefix == "xmlns" || attribute.Name == "xmlns") {
                    if (!namespaceNames.Add(attribute.Name) || imported.HasAttribute(attribute.Name)) continue;
                    imported.Attributes.Append((XmlAttribute)input.ImportNode(attribute, deep: true));
                    continue;
                }
                if (!includeInheritedXmlAttributes || attribute.NamespaceURI != "http://www.w3.org/XML/1998/namespace") continue;
                string attributeKey = attribute.NamespaceURI + "\0" + attribute.LocalName;
                if (!inheritedXmlAttributeNames.Add(attributeKey) ||
                    imported.HasAttribute(attribute.LocalName, attribute.NamespaceURI)) {
                    continue;
                }
                imported.Attributes.Append((XmlAttribute)input.ImportNode(attribute, deep: true));
            }
        }
        input.AppendChild(imported);
        return provider.CanonicalizeXml(Encoding.UTF8.GetBytes(input.OuterXml), algorithm, inclusiveNamespacesPrefixList, maxOutputBytes);
    }

    private static XmlDocument LoadSignatureXml(byte[] bytes, long maxBytes) {
        if (bytes.LongLength > maxBytes) throw new OfficeLimitExceededException("security", "MaxSignatureBytes", maxBytes, message: "The XML signature exceeds the " + maxBytes + " byte limit.");
        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = maxBytes
        };
        var document = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
        using var stream = new MemoryStream(bytes, writable: false);
        using XmlReader reader = XmlReader.Create(stream, settings);
        document.Load(reader);
        return document;
    }

    /// <summary>Bounds timestamp-token count and bytes across every signature part in one validation.</summary>
    private sealed class TimestampValidationBudget {
        private readonly int _maxTokens;
        private readonly long _maxBytes;
        private int _tokens;
        private long _bytes;

        internal TimestampValidationBudget(int maxTokens, long maxTimestampBytes) {
            _maxTokens = maxTokens;
            _maxBytes = maxTimestampBytes > long.MaxValue / maxTokens ? long.MaxValue : maxTimestampBytes * maxTokens;
        }

        internal void ReserveToken() {
            if (_tokens >= _maxTokens) {
                throw new InvalidDataException("The validation exceeds the " + _maxTokens + " aggregate timestamp-token limit.");
            }
            _tokens++;
        }

        internal void ReserveBytes(long byteCount) {
            if (byteCount < 0 || _bytes > _maxBytes - byteCount) {
                throw new InvalidDataException("The validation exceeds the " + _maxBytes + " byte aggregate timestamp-token limit.");
            }
            _bytes += byteCount;
        }
    }
}
