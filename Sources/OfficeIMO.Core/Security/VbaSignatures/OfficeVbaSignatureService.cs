using System.Security.Cryptography;
using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Security;

/// <summary>Shared bounded VBA signature inspection, managed validation, and portable signing.</summary>
internal static partial class OfficeVbaSignatureService {
    private const string VbaProjectContentType = "application/vnd.ms-office.vbaProject";
    private const string LegacyRelationship = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature";
    private const string AgileRelationship = "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile";
    private const string AgileCompatibilityRelationship = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignatureAgile";
    private const string V3Relationship = "http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3";

    /// <summary>Inspects VBA signature profile carriers without performing cryptographic validation.</summary>
    public static OfficeVbaSignatureInfo Inspect(
        string path,
        OfficeVbaSignatureInspectionOptions? options = null) =>
        InspectCore(path, null, options ?? new OfficeVbaSignatureInspectionOptions(), written: null);

    /// <summary>Inspects and cryptographically validates VBA signature profile carriers.</summary>
    public static OfficeVbaSignatureInfo Inspect(
        string path,
        IOfficeSecurityProvider securityProvider,
        OfficeVbaSignatureInspectionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(securityProvider);
        return InspectCore(path, securityProvider, options ?? new OfficeVbaSignatureInspectionOptions(), written: null);
    }

    /// <summary>Validates the highest-precedence VBA signature against CMS policy and managed MS-OVBA content binding.</summary>
    public static OfficeVbaSignatureValidationResult Validate(
        string path,
        IOfficeSecurityProvider securityProvider,
        OfficeVbaSignatureInspectionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(securityProvider);
        return ValidateCore(path, securityProvider, options ?? new OfficeVbaSignatureInspectionOptions(), written: null);
    }

    private static OfficeVbaSignatureValidationResult ValidateCore(
        string path,
        IOfficeSecurityProvider securityProvider,
        OfficeVbaSignatureInspectionOptions options,
        IReadOnlyDictionary<OfficeVbaSignatureProfile, byte[]>? written) {
        OfficeVbaSignatureInfo info = InspectCore(path, securityProvider, options, written);
        var findings = new List<OfficeVbaSignatureFinding>(info.Findings);
        findings.AddRange(info.Signatures.SelectMany(signature => signature.Findings));
        OfficeVbaSignaturePartInfo? selected = info.Signatures
            .OrderByDescending(signature => signature.Profile)
            .FirstOrDefault();
        if (selected == null) {
            findings.Add(Finding("VbaSignatureNotPresent", OfficePackageSignatureValidationState.NotPresent,
                "The VBA project does not contain a signature profile."));
            return new OfficeVbaSignatureValidationResult(info, true,
                OfficePackageSignatureValidationState.NotPresent, IsRevocationRequired(options), findings);
        }
        if (options.RequireV3Signature && selected.Profile != OfficeVbaSignatureProfile.V3) {
            findings.Add(Finding("VbaV3SignatureRequired", OfficePackageSignatureValidationState.Failed,
                "Policy requires a V3 VBA signature, but the highest-precedence signature is the " + selected.Profile + " profile.",
                selected.Profile));
        }
        if (options.RequireTimestamp && selected.TimestampStatus != OfficePackageSignatureValidationState.Passed) {
            findings.Add(Finding("VbaTimestampRequired", OfficePackageSignatureValidationState.Failed,
                "Policy requires a verified timestamp, but the selected VBA signature's timestamp status is " + selected.TimestampStatus + ".",
                selected.Profile));
        }
        if (string.IsNullOrWhiteSpace(selected.SubjectDigestAlgorithmOid) || selected.SubjectDigest == null) {
            findings.Add(Finding("VbaSubjectDigestMissing", OfficePackageSignatureValidationState.Failed,
                "The highest VBA signature profile does not contain a bounded Authenticode Office SIP digest.", selected.Profile));
            return new OfficeVbaSignatureValidationResult(info, true,
                OfficePackageSignatureValidationState.Failed, IsRevocationRequired(options), findings);
        }
        if (!TryReadVbaProject(info.FilePath, info.MacroProjectUri!, options,
                out byte[] projectBytes, out string readDetail)) {
            findings.Add(Finding("VbaManagedCanonicalizationFailed", OfficePackageSignatureValidationState.Failed,
                readDetail, selected.Profile));
            return new OfficeVbaSignatureValidationResult(info, true,
                OfficePackageSignatureValidationState.Failed, IsRevocationRequired(options), findings);
        }
        if (!OfficeVbaProjectCanonicalizer.TryCreate(projectBytes, options.MaxMacroProjectBytes,
                out OfficeVbaProjectCanonicalizer.Result? canonical, out string canonicalDetail)
            || canonical == null) {
            findings.Add(Finding("VbaManagedCanonicalizationFailed", OfficePackageSignatureValidationState.Failed,
                canonicalDetail, selected.Profile));
            return new OfficeVbaSignatureValidationResult(info, true,
                OfficePackageSignatureValidationState.Failed, IsRevocationRequired(options), findings);
        }
        byte[] expected = selected.Profile switch {
            OfficeVbaSignatureProfile.Legacy => canonical.ComputeLegacyHash(),
            OfficeVbaSignatureProfile.Agile => canonical.ComputeAgileHash(),
            OfficeVbaSignatureProfile.V3 => canonical.ComputeV3Hash(),
            _ => Array.Empty<byte>()
        };
        bool managedValid = CryptographicEquals(expected, selected.SubjectDigest);
        findings.Add(Finding(managedValid ? "VbaManagedContentBindingValid" : "VbaManagedContentBindingInvalid",
            managedValid ? OfficePackageSignatureValidationState.Passed : OfficePackageSignatureValidationState.Failed,
            managedValid
                ? "The signed digest matches the bounded managed MS-OVBA canonicalization transcript."
                : "The signed digest does not match the bounded managed MS-OVBA canonicalization transcript.",
            selected.Profile));

        if (options is OfficeVbaSigningOptions signingOptions && signingOptions.ValidateWithWindowsSipWhenAvailable) {
            byte[] sipExpected = selected.Profile == OfficeVbaSignatureProfile.Legacy
                ? canonical.ComputeLegacySipHash()
                : expected;
            OfficeVbaContentBindingResult sip = OfficeVbaWindowsSip.ValidateContentBinding(
                info.FilePath, selected.Profile, selected.SubjectDigestAlgorithmOid!, sipExpected,
                selected.Profile == OfficeVbaSignatureProfile.Legacy ? selected.SubjectDigest : null);
            findings.Add(Finding(sip.IsSupported
                    ? sip.IsValid ? "VbaWindowsSipDifferentialValid" : "VbaWindowsSipDifferentialInvalid"
                    : "VbaWindowsSipDifferentialUnavailable",
                sip.IsSupported
                    ? sip.IsValid ? OfficePackageSignatureValidationState.Passed : OfficePackageSignatureValidationState.Failed
                    : OfficePackageSignatureValidationState.Unsupported,
                sip.Detail, selected.Profile));
            if (sip.IsSupported && !sip.IsValid) managedValid = false;
        }
        return new OfficeVbaSignatureValidationResult(info, true,
            managedValid ? OfficePackageSignatureValidationState.Passed : OfficePackageSignatureValidationState.Failed,
            IsRevocationRequired(options), findings);
    }

    private static OfficeVbaSignatureInfo InspectCore(
        string filePath,
        IOfficeSecurityProvider? securityProvider,
        OfficeVbaSignatureInspectionOptions options,
        IReadOnlyDictionary<OfficeVbaSignatureProfile, byte[]>? written) {
        ValidateOptions(options);
        string fullPath = NormalizePath(filePath);
        bool macroEnabled = IsMacroEnabledPath(fullPath);
        var findings = new List<OfficeVbaSignatureFinding>();
        if (!macroEnabled) findings.Add(Finding(global::OfficeIMO.OfficeDiagnosticCodes.MacroEnabledFormatRequired,
            OfficePackageSignatureValidationState.Failed,
            "VBA signature operations require DOCM, DOTM, XLSM, XLTM, XLAM, XLSB, PPTM, POTM, PPSM, or PPAM."));
        var file = new FileInfo(fullPath);
        if (!file.Exists) {
            findings.Add(Finding(global::OfficeIMO.OfficeDiagnosticCodes.FileNotFound, OfficePackageSignatureValidationState.Failed,
                "The Office package does not exist: " + fullPath));
            return Empty(fullPath, macroEnabled, findings);
        }
        if (file.Length > options.Package.MaxPackageBytes) {
            findings.Add(Finding(global::OfficeIMO.OfficeDiagnosticCodes.PackageByteLimitExceeded, OfficePackageSignatureValidationState.Failed,
                "The Office package exceeds the configured byte limit."));
            return Empty(fullPath, macroEnabled, findings);
        }

        try {
            byte[] packageBytes = File.ReadAllBytes(fullPath);
            using var archive = new OfficePackageSignatureArchive(
                packageBytes, options.Package.MaxPackageParts, options.Package.MaxPartBytes);
            string[] vbaParts = archive.PartUris.Where(uri =>
                    archive.TryGetContentType(uri, out string contentType) &&
                    string.Equals(contentType, VbaProjectContentType, StringComparison.OrdinalIgnoreCase) ||
                    uri.EndsWith("/vbaProject.bin", StringComparison.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            if (vbaParts.Length == 0) {
                findings.Add(Finding(global::OfficeIMO.OfficeDiagnosticCodes.MacroProjectNotPresent, OfficePackageSignatureValidationState.NotPresent,
                    "The Office package does not contain vbaProject.bin."));
                return Empty(fullPath, macroEnabled, findings);
            }
            if (vbaParts.Length > 1) {
                findings.Add(Finding("MultipleMacroProjects", OfficePackageSignatureValidationState.Failed,
                    "The Office package declares more than one VBA project part."));
                return Empty(fullPath, macroEnabled, findings);
            }

            string vbaUri = vbaParts[0];
            byte[] vbaBytes = archive.ReadPart(vbaUri, options.MaxMacroProjectBytes, nameof(options.MaxMacroProjectBytes));
            string hash;
            using (SHA256 algorithm = SHA256.Create()) {
                hash = BitConverter.ToString(algorithm.ComputeHash(vbaBytes)).Replace("-", string.Empty);
            }
            IReadOnlyList<OfficeVbaSignaturePartInfo> signatures = InspectRelationships(
                archive, vbaUri, securityProvider, options, findings, written);
            return new OfficeVbaSignatureInfo(fullPath, macroEnabled, true, vbaUri,
                vbaBytes.LongLength, hash, signatures, findings);
        } catch (Exception exception) when (exception is IOException or InvalidDataException or XmlException or CryptographicException) {
            findings.Add(Finding("VbaSignatureInspectionFailed", OfficePackageSignatureValidationState.Failed,
                "The VBA signature package structure could not be inspected. " + exception.Message));
            return Empty(fullPath, macroEnabled, findings);
        }
    }

    private static IReadOnlyList<OfficeVbaSignaturePartInfo> InspectRelationships(
        OfficePackageSignatureArchive archive,
        string vbaUri,
        IOfficeSecurityProvider? provider,
        OfficeVbaSignatureInspectionOptions options,
        ICollection<OfficeVbaSignatureFinding> findings,
        IReadOnlyDictionary<OfficeVbaSignatureProfile, byte[]>? written) {
        string relationshipsUri = GetRelationshipPartUri(vbaUri);
        if (!archive.ContainsPart(relationshipsUri)) return Array.Empty<OfficeVbaSignaturePartInfo>();
        XDocument relationships = LoadXml(archive.ReadPart(relationshipsUri, options.MaxSignatureBytes, nameof(options.MaxSignatureBytes)));
        XElement[] declarations = relationships.Descendants()
            .Where(element => element.Name.LocalName == "Relationship")
            .Take(options.MaxRelationships + 1)
            .ToArray();
        if (declarations.Length > options.MaxRelationships) {
            throw new OfficeLimitExceededException("security", "MaxRelationships", options.MaxRelationships, message: "The VBA project has more relationships than the configured limit.");
        }

        var signatures = new List<OfficeVbaSignaturePartInfo>();
        var profiles = new HashSet<OfficeVbaSignatureProfile>();
        long totalBytes = 0;
        ICmsVerificationSession? session = provider != null && options.ValidateCms
            ? provider.CreateCmsVerificationSession(written != null ? options.CmsVerification.ForSigning() : options.CmsVerification)
            : null;
        try {
            foreach (XElement declaration in declarations) {
                string? relationshipType = (string?)declaration.Attribute("Type");
                if (!TryGetProfile(relationshipType, out OfficeVbaSignatureProfile profile)) continue;
                if (string.Equals((string?)declaration.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) {
                    findings.Add(Finding("VbaSignatureExternalTarget", OfficePackageSignatureValidationState.Failed,
                        "A VBA signature relationship targets an external resource.", profile));
                    continue;
                }
                if (!profiles.Add(profile)) {
                    findings.Add(Finding("DuplicateVbaSignatureProfile", OfficePackageSignatureValidationState.Failed,
                        "More than one " + profile + " VBA signature relationship is present.", profile));
                    continue;
                }
                string? target = (string?)declaration.Attribute("Target");
                string? partUri = ResolvePartUri(vbaUri, target);
                if (partUri == null || !archive.ContainsPart(partUri)) {
                    findings.Add(Finding("VbaSignaturePartMissing", OfficePackageSignatureValidationState.Failed,
                        "The " + profile + " VBA signature target is missing.", profile));
                    continue;
                }
                byte[] encoded = archive.ReadPart(partUri, options.MaxSignatureBytes, nameof(options.MaxSignatureBytes));
                totalBytes = checked(totalBytes + encoded.LongLength);
                if (totalBytes > options.MaxTotalSignatureBytes) {
                    throw new OfficeLimitExceededException("security", "MaxTotalSignatureBytes", options.MaxTotalSignatureBytes, message: "The aggregate VBA signature bytes exceed the configured limit.");
                }
                // The signing policy may allow certificate downloads, so it only applies to the signatures this process wrote.
                if (written != null && !(written.TryGetValue(profile, out byte[]? expected) && encoded.SequenceEqual(expected))) {
                    findings.Add(Finding("VbaSignatureUnexpected", OfficePackageSignatureValidationState.Failed,
                        "The package still contains a " + profile + " VBA signature that was not created by this signing operation.", profile));
                    continue;
                }
                archive.TryGetContentType(partUri, out string contentType);
                signatures.Add(InspectPart(profile, partUri, relationshipType!, contentType ?? string.Empty,
                    encoded, session, options));
            }
        } finally {
            session?.Dispose();
        }
        return signatures.OrderBy(signature => signature.Profile).ToArray();
    }

    private static OfficeVbaSignaturePartInfo InspectPart(
        OfficeVbaSignatureProfile profile,
        string uri,
        string relationshipType,
        string contentType,
        byte[] encoded,
        ICmsVerificationSession? session,
        OfficeVbaSignatureInspectionOptions options) {
        var findings = new List<OfficeVbaSignatureFinding>();
        string expectedContentType = GetContentType(profile);
        if (!string.Equals(contentType, expectedContentType, StringComparison.OrdinalIgnoreCase)) {
            findings.Add(Finding("VbaSignatureContentTypeUnexpected", OfficePackageSignatureValidationState.Failed,
                "The " + profile + " signature content type is '" + contentType + "' instead of '" + expectedContentType + "'.", profile));
        }
        if (!TryExtractCms(encoded, options.CmsVerification.MaxEncodedBytes, out byte[] cmsBytes, out string detail)) {
            findings.Add(Finding("VbaSignatureContainerMalformed", OfficePackageSignatureValidationState.Failed, detail, profile));
            return Part(profile, uri, relationshipType, contentType, encoded.LongLength, false,
                OfficePackageSignatureValidationState.Failed, OfficePackageSignatureValidationState.NotChecked,
                OfficePackageSignatureValidationState.NotChecked, OfficePackageSignatureValidationState.NotChecked,
                null, null, null, null, findings);
        }
        if (session == null) {
            return Part(profile, uri, relationshipType, contentType, encoded.LongLength, true,
                OfficePackageSignatureValidationState.NotChecked, OfficePackageSignatureValidationState.NotChecked,
                OfficePackageSignatureValidationState.NotChecked, OfficePackageSignatureValidationState.NotChecked,
                null, null, null, null, findings);
        }

        CmsVerificationResult cms = session.Verify(cmsBytes, CertificateValidationPurpose.DocumentSigning);
        findings.AddRange(cms.Findings.Select(finding => Finding(finding.Code,
            finding.Severity == OfficeDiagnosticSeverity.Error
                ? OfficePackageSignatureValidationState.Failed
                : OfficePackageSignatureValidationState.NotChecked,
            finding.Message, profile)));
        CmsSignerVerificationResult? signer = cms.Signers.Count == 1 ? cms.Signers[0] : null;
        if (signer == null) findings.Add(Finding("VbaSignatureSignerCountInvalid",
            OfficePackageSignatureValidationState.Failed,
            "A VBA signature profile must contain exactly one CMS signer.", profile));
        return Part(profile, uri, relationshipType, contentType, encoded.LongLength, cms.Parsed,
            signer != null && cms.IsCryptographicallyValid
                ? OfficePackageSignatureValidationState.Passed : OfficePackageSignatureValidationState.Failed,
            signer == null ? OfficePackageSignatureValidationState.NotPresent : Map(signer.CertificateValidation.ChainStatus),
            signer == null ? OfficePackageSignatureValidationState.NotPresent : Map(signer.CertificateValidation.RevocationStatus),
            signer == null ? OfficePackageSignatureValidationState.NotPresent : Map(signer.TimestampStatus),
            signer?.Subject, signer?.Thumbprint,
            cms.AuthenticodeIndirectData?.DigestAlgorithmOid,
            cms.AuthenticodeIndirectData?.Digest,
            findings.Concat(cms.Signers.SelectMany(item => item.Findings).Select(finding => Finding(finding.Code,
                finding.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficePackageSignatureValidationState.Failed
                    : OfficePackageSignatureValidationState.NotChecked,
                finding.Message, profile))).ToArray());
    }

    private static OfficeVbaSignaturePartInfo Part(OfficeVbaSignatureProfile profile, string uri,
        string relationshipType, string contentType, long length, bool cmsParsed,
        OfficePackageSignatureValidationState crypto, OfficePackageSignatureValidationState chain,
        OfficePackageSignatureValidationState revocation, OfficePackageSignatureValidationState timestamp,
        string? subject, string? thumbprint, string? digestAlgorithm, byte[]? digest,
        IReadOnlyList<OfficeVbaSignatureFinding> findings) =>
        new(profile, uri, relationshipType, contentType, length, cmsParsed, crypto, chain,
            revocation, timestamp, subject, thumbprint, digestAlgorithm, digest, findings);

    private static bool TryExtractCms(byte[] encoded, long maxCmsBytes, out byte[] cms, out string detail) {
        const int headerLength = 36;
        cms = Array.Empty<byte>();
        detail = string.Empty;
        if (encoded.Length < headerLength) {
            detail = "The VBA signature part is shorter than DigSigInfoSerialized.";
            return false;
        }
        int infoOffset = 0;
        uint signatureLength;
        uint offset;
        uint outerLength = ReadUInt32(encoded, 0);
        uint serializedPointer = ReadUInt32(encoded, 4);
        if (serializedPointer == 8 && outerLength == encoded.Length - 8 &&
            serializedPointer <= encoded.Length - headerLength) {
            infoOffset = checked((int)serializedPointer);
            signatureLength = ReadUInt32(encoded, infoOffset);
            offset = ReadUInt32(encoded, infoOffset + 4);
        } else {
            signatureLength = outerLength;
            if (serializedPointer != 44) {
                detail = "The VBA signature CMS offset is outside the bounded signature part.";
                return false;
            }
            offset = serializedPointer - 8;
        }
        if (signatureLength == 0 || signatureLength > maxCmsBytes || offset > encoded.Length ||
            signatureLength > encoded.Length - offset) {
            detail = "The VBA signature CMS offset or length is outside the bounded signature part.";
            return false;
        }
        cms = new byte[signatureLength];
        Buffer.BlockCopy(encoded, checked((int)offset), cms, 0, checked((int)signatureLength));
        return true;
    }

    private static uint ReadUInt32(byte[] bytes, int offset) =>
        (uint)(bytes[offset] | bytes[offset + 1] << 8 | bytes[offset + 2] << 16 | bytes[offset + 3] << 24);

    private static bool IsRevocationRequired(OfficeVbaSignatureInspectionOptions? options) =>
        options != null && options.CmsVerification.CertificateValidation.RevocationMode !=
            System.Security.Cryptography.X509Certificates.X509RevocationMode.NoCheck;

    private static bool CryptographicEquals(byte[] expected, byte[] actual) {
        if (expected.Length != actual.Length) return false;
        int difference = 0;
        for (int index = 0; index < expected.Length; index++) difference |= expected[index] ^ actual[index];
        return difference == 0;
    }

    private static bool TryReadVbaProject(string filePath, string vbaPartUri,
        OfficeVbaSignatureInspectionOptions options, out byte[] bytes, out string detail) {
        bytes = Array.Empty<byte>();
        detail = string.Empty;
        try {
            byte[] packageBytes = File.ReadAllBytes(filePath);
            using var archive = new OfficePackageSignatureArchive(
                packageBytes, options.Package.MaxPackageParts, options.Package.MaxPartBytes);
            bytes = archive.ReadPart(vbaPartUri, options.MaxMacroProjectBytes, nameof(options.MaxMacroProjectBytes));
            return true;
        } catch (Exception exception) when (exception is IOException or InvalidDataException or OverflowException) {
            detail = "The VBA project could not be read for managed canonicalization. " + exception.Message;
            return false;
        }
    }

    private static string GetRelationshipPartUri(string partUri) {
        string normalized = OfficePackageSignatureArchive.NormalizePartUri(partUri);
        int slash = normalized.LastIndexOf('/');
        string directory = slash <= 0 ? string.Empty : normalized.Substring(0, slash);
        string name = normalized.Substring(slash + 1);
        return directory + "/_rels/" + name + ".rels";
    }

    private static string? ResolvePartUri(string sourcePartUri, string? target) {
        if (string.IsNullOrWhiteSpace(target)) return null;
        if (target!.StartsWith("/", StringComparison.Ordinal)) return OfficePackageSignatureArchive.NormalizePartUri(target);
        string source = OfficePackageSignatureArchive.NormalizePartUri(sourcePartUri);
        int slash = source.LastIndexOf('/');
        string combined = (slash <= 0 ? "/" : source.Substring(0, slash + 1)) + target;
        var segments = new List<string>();
        foreach (string segment in combined.Split('/')) {
            if (segment.Length == 0 || segment == ".") continue;
            if (segment == "..") {
                if (segments.Count == 0) return null;
                segments.RemoveAt(segments.Count - 1);
            } else segments.Add(segment);
        }
        return "/" + string.Join("/", segments);
    }

    private static bool TryGetProfile(string? relationshipType, out OfficeVbaSignatureProfile profile) {
        if (string.Equals(relationshipType, LegacyRelationship, StringComparison.Ordinal)) {
            profile = OfficeVbaSignatureProfile.Legacy;
            return true;
        }
        if (string.Equals(relationshipType, AgileRelationship, StringComparison.Ordinal) ||
            string.Equals(relationshipType, AgileCompatibilityRelationship, StringComparison.Ordinal)) {
            profile = OfficeVbaSignatureProfile.Agile;
            return true;
        }
        if (string.Equals(relationshipType, V3Relationship, StringComparison.Ordinal)) {
            profile = OfficeVbaSignatureProfile.V3;
            return true;
        }
        profile = default;
        return false;
    }

    private static string GetContentType(OfficeVbaSignatureProfile profile) => profile switch {
        OfficeVbaSignatureProfile.Legacy => "application/vnd.ms-office.vbaProjectSignature",
        OfficeVbaSignatureProfile.Agile => "application/vnd.ms-office.vbaProjectSignatureAgile",
        OfficeVbaSignatureProfile.V3 => "application/vnd.ms-office.vbaProjectSignatureV3",
        _ => throw new ArgumentOutOfRangeException(nameof(profile))
    };

    private static bool IsMacroEnabledPath(string path) {
        string extension = Path.GetExtension(path);
        return new[] { ".docm", ".dotm", ".xlsm", ".xltm", ".xlam", ".xlsb", ".pptm", ".potm", ".ppsm", ".ppam" }
            .Contains(extension, StringComparer.OrdinalIgnoreCase);
    }

    private static void ValidateOptions(OfficeVbaSignatureInspectionOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        options.Package.Validate();
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxMacroProjectBytes, nameof(options.MaxMacroProjectBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxSignatureBytes, nameof(options.MaxSignatureBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxTotalSignatureBytes, nameof(options.MaxTotalSignatureBytes));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxRelationships, nameof(options.MaxRelationships));
    }

    private static XDocument LoadXml(byte[] bytes) {
        using var stream = new MemoryStream(bytes, writable: false);
        using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = Math.Max(1, bytes.LongLength)
        });
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    private static string NormalizePath(string filePath) {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        return Path.GetFullPath(filePath);
    }

    private static OfficeVbaSignatureInfo Empty(string filePath, bool macroEnabled,
        IReadOnlyList<OfficeVbaSignatureFinding> findings) =>
        new(filePath, macroEnabled, false, null, null, null,
            Array.Empty<OfficeVbaSignaturePartInfo>(), findings);

    private static OfficeVbaSignatureFinding Finding(string code,
        OfficePackageSignatureValidationState state, string message,
        OfficeVbaSignatureProfile? profile = null) => new(code, state, message, profile);

    private static OfficePackageSignatureValidationState Map(SecurityValidationStatus status) => status switch {
        SecurityValidationStatus.Valid => OfficePackageSignatureValidationState.Passed,
        SecurityValidationStatus.Invalid => OfficePackageSignatureValidationState.Failed,
        SecurityValidationStatus.NotPerformed => OfficePackageSignatureValidationState.NotChecked,
        _ => OfficePackageSignatureValidationState.Unsupported
    };
}
