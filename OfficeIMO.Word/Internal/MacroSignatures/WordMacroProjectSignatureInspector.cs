using System.Security.Cryptography;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Security;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    internal static class WordMacroProjectSignatureInspector {
        internal sealed class InspectionBudget : IDisposable {
            internal InspectionBudget(
                WordMacroProjectSignatureInspectionOptions options,
                IOfficeSecurityProvider? securityProvider) {
                CmsSession = options.ValidateCms && securityProvider != null
                    ? securityProvider.CreateCmsVerificationSession(options.CmsVerification)
                    : null;
            }

            internal ICmsVerificationSession? CmsSession { get; }

            public void Dispose() => CmsSession?.Dispose();
        }

        internal const string LegacyRelationship = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature";
        internal const string AgileRelationship = "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile";
        internal const string AgileRelationshipCompatibility = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignatureAgile";
        internal const string V3Relationship = "http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3";

        private const string ProjectRelationshipType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        private const string ProjectContentType = "application/vnd.ms-office.vbaProject";
        private const string LegacyContentType = "application/vnd.ms-office.vbaProjectSignature";
        private const string AgileContentType = "application/vnd.ms-office.vbaProjectSignatureAgile";
        private const string V3ContentType = "application/vnd.ms-office.vbaProjectSignatureV3";

        internal static WordMacroProjectSignatureInfo Inspect(
            string filePath,
            WordMacroProjectSignatureInspectionOptions? options = null) {
            options ??= new WordMacroProjectSignatureInspectionOptions();
            using var operationBudget = new InspectionBudget(options, securityProvider: null);
            return Inspect(filePath, options, operationBudget, profileFilter: null, validateCmsOverride: false);
        }

        internal static WordMacroProjectSignatureInfo Inspect(
            string filePath,
            IOfficeSecurityProvider securityProvider,
            WordMacroProjectSignatureInspectionOptions? options = null) {
            ArgumentNullException.ThrowIfNull(securityProvider);
            options ??= new WordMacroProjectSignatureInspectionOptions();
            using var operationBudget = new InspectionBudget(options, securityProvider);
            return Inspect(filePath, options, operationBudget);
        }

        internal static WordMacroProjectSignatureInfo Inspect(
            string filePath,
            WordMacroProjectSignatureInspectionOptions? options,
            InspectionBudget? operationBudget,
            WordMacroProjectSignatureProfile? profileFilter = null,
            bool? validateCmsOverride = null,
            Action? afterSnapshotCaptured = null) {
            options ??= new WordMacroProjectSignatureInspectionOptions();
            ValidateOptions(options);
            operationBudget ??= new InspectionBudget(options, securityProvider: null);

            string fullPath = NormalizePath(filePath);
            bool macroEnabled = IsMacroEnabledPath(fullPath);
            var findings = new List<WordMacroProjectSignatureFinding>();
            if (!macroEnabled) {
                findings.Add(Finding("macro-enabled-format-required", WordSignatureValidationState.Failed,
                    "VBA signature inspection supports saved DOCM and DOTM packages only."));
            }
            if (!File.Exists(fullPath)) {
                findings.Add(Finding("file-not-found", WordSignatureValidationState.Failed,
                    "The Word package does not exist: " + fullPath));
                return Empty(fullPath, macroEnabled, findings);
            }

            var file = new FileInfo(fullPath);
            if (file.Length > options.PackageSecurity.MaxPackageBytes) {
                findings.Add(Finding("package-byte-limit-exceeded", WordSignatureValidationState.Failed,
                    "The Word package exceeds the configured " + options.PackageSecurity.MaxPackageBytes + " byte limit."));
                return Empty(fullPath, macroEnabled, findings);
            }

            string? discoveredVbaUri = null;
            long? discoveredVbaLength = null;
            string? discoveredVbaHash = null;
            try {
                byte[] packageBytes;
                using (FileStream fileStream = File.OpenRead(fullPath)) {
                    packageBytes = OfficePackageSecurityInspector.ReadAndValidate(
                        fileStream,
                        options.PackageSecurity);
                }
                afterSnapshotCaptured?.Invoke();
                using var packageStream = new MemoryStream(packageBytes, 0, packageBytes.Length, writable: false, publiclyVisible: true);
                using OfficeOpcPackage package = OfficeOpcPackage.Open(packageStream, leaveOpen: true);
                if (package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType) is { } mainPart) {
                    package.RequireContentType(mainPart,
                        WordPackageModel.DocumentMainContentType,
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
                        "application/vnd.ms-word.document.macroEnabled.main+xml",
                        "application/vnd.ms-word.template.macroEnabledTemplate.main+xml");
                    discoveredVbaUri = package.GetRelatedPartName(mainPart, ProjectRelationshipType);
                }
                if (discoveredVbaUri == null) {
                    findings.Add(Finding("macro-project-not-present", WordSignatureValidationState.NotPresent,
                        "The Word package does not contain a VBA project part."));
                    return Empty(fullPath, macroEnabled, findings);
                }

                if (!package.PartExists(discoveredVbaUri)) {
                    findings.Add(Finding("macro-project-part-missing", WordSignatureValidationState.Failed,
                        "The VBA project relationship target is missing from the package."));
                    return PartialOrEmpty(fullPath, macroEnabled, discoveredVbaUri, null, null, findings);
                }

                package.RequireContentType(discoveredVbaUri, ProjectContentType);
                long projectLength = GetBoundedPartLength(package, discoveredVbaUri, options.MaxMacroProjectBytes);
                using (SHA256 hash = SHA256.Create())
                using (var hashingStream = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write)) {
                    package.CopyPartTo(discoveredVbaUri, hashingStream);
                    hashingStream.FlushFinalBlock();
                    discoveredVbaHash = BitConverter.ToString(hash.Hash!).Replace("-", string.Empty);
                }
                discoveredVbaLength = projectLength;
                IReadOnlyList<WordMacroProjectSignaturePartInfo> signatures = InspectSignatureRelationships(
                    package, discoveredVbaUri, options, operationBudget, profileFilter, validateCmsOverride, findings);
                return new WordMacroProjectSignatureInfo(fullPath, macroEnabled, true,
                    discoveredVbaUri, discoveredVbaLength, discoveredVbaHash, signatures, findings);
            } catch (OfficePackageSecurityException exception) {
                findings.Add(Finding("PackageSecurity" + exception.Rule, WordSignatureValidationState.Failed,
                    "The Word package failed the shared security policy before Open XML parsing. " + exception.Message));
                return Empty(fullPath, macroEnabled, findings);
            } catch (Exception exception) when (IsInspectionException(exception)) {
                findings.Add(Finding("macro-signature-inspection-failed", WordSignatureValidationState.Failed,
                    "The VBA signature package structure could not be inspected. " + exception.Message));
                return PartialOrEmpty(
                    fullPath,
                    macroEnabled,
                    discoveredVbaUri,
                    discoveredVbaLength,
                    discoveredVbaHash,
                    findings);
            }
        }

        internal static void ValidateOptions(WordMacroProjectSignatureInspectionOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxMacroProjectBytes, nameof(options.MaxMacroProjectBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxSignatureBytes, nameof(options.MaxSignatureBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxTotalSignatureBytes, nameof(options.MaxTotalSignatureBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxRelationships, nameof(options.MaxRelationships));
            OfficePackageSecurityInspector.ValidateOptions(options.PackageSecurity);
            ValidateCmsOptions(options.CmsVerification);
        }

        internal static bool IsMacroEnabledPath(string filePath) {
            string extension = Path.GetExtension(filePath);
            return string.Equals(extension, ".docm", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(extension, ".dotm", StringComparison.OrdinalIgnoreCase);
        }

        private static IReadOnlyList<WordMacroProjectSignaturePartInfo> InspectSignatureRelationships(
            OfficeOpcPackage package,
            string vbaPart,
            WordMacroProjectSignatureInspectionOptions options,
            InspectionBudget operationBudget,
            WordMacroProjectSignatureProfile? profileFilter,
            bool? validateCmsOverride,
            ICollection<WordMacroProjectSignatureFinding> findings) {
            var signatures = new List<WordMacroProjectSignaturePartInfo>();
            var profiles = new HashSet<WordMacroProjectSignatureProfile>();
            long aggregateBytes = 0;
            int relationshipCount = 0;
            foreach (OfficeOpcRelationship relationship in package.GetRelationships(vbaPart)) {
                relationshipCount++;
                if (relationshipCount > options.MaxRelationships) {
                    throw new InvalidDataException("The VBA project has more than " + options.MaxRelationships + " relationships.");
                }
                if (!TryGetProfile(relationship.Type, out WordMacroProjectSignatureProfile profile)) {
                    continue;
                }
                if (profileFilter.HasValue && profile != profileFilter.Value) continue;
                if (relationship.IsExternal) {
                    findings.Add(Finding("macro-signature-external-target", WordSignatureValidationState.Failed,
                        "A VBA signature relationship targets an external resource.", profile));
                    continue;
                }

                string? partUri = relationship.TargetPartName;
                if (partUri == null || !package.PartExists(partUri)) {
                    findings.Add(Finding("macro-signature-part-missing", WordSignatureValidationState.Failed,
                        "The " + profile + " VBA signature relationship target is missing.", profile));
                    continue;
                }
                if (!profiles.Add(profile)) {
                    findings.Add(Finding("duplicate-macro-signature-profile", WordSignatureValidationState.Failed,
                        "More than one " + profile + " VBA signature relationship is present.", profile));
                    continue;
                }

                long length = GetBoundedPartLength(package, partUri, options.MaxSignatureBytes);
                aggregateBytes = checked(aggregateBytes + length);
                if (aggregateBytes > options.MaxTotalSignatureBytes) {
                    throw new InvalidDataException("The aggregate VBA signature bytes exceed the configured " +
                        options.MaxTotalSignatureBytes + " byte limit.");
                }

                string contentType = package.GetContentType(partUri) ?? throw new InvalidDataException("The package part '" + partUri + "' has no content type.");
                using OfficePooledBytes encodedPart = package.ReadPart(partUri);
                signatures.Add(InspectSignaturePart(partUri, contentType, relationship.Type,
                    profile, encodedPart, options, operationBudget, validateCmsOverride));
            }

            signatures.Sort((left, right) => left.Profile.CompareTo(right.Profile));
            return signatures;
        }

        private static WordMacroProjectSignaturePartInfo InspectSignaturePart(
            string partUri,
            string contentType,
            string relationshipType,
            WordMacroProjectSignatureProfile profile,
            OfficePooledBytes encodedPart,
            WordMacroProjectSignatureInspectionOptions options,
            InspectionBudget operationBudget,
            bool? validateCmsOverride) {
            long length = encodedPart.Length;
            var findings = new List<WordMacroProjectSignatureFinding>();
            string expectedContentType = GetExpectedContentType(profile);
            if (!string.Equals(contentType, expectedContentType, StringComparison.OrdinalIgnoreCase)) {
                findings.Add(Finding("macro-signature-content-type-unexpected", WordSignatureValidationState.Failed,
                    "The " + profile + " signature part content type is '" + contentType +
                    "' instead of '" + expectedContentType + "'.", profile));
            }
            if (!(validateCmsOverride ?? options.ValidateCms)) {
                return CreatePartInfo(profile, partUri, contentType, relationshipType, length, false,
                    WordSignatureValidationState.NotChecked, WordSignatureValidationState.NotChecked,
                    WordSignatureValidationState.NotChecked, WordSignatureValidationState.NotChecked,
                    null, null, findings);
            }

            if (operationBudget.CmsSession == null) {
                findings.Add(Finding("security-provider-required", WordSignatureValidationState.NotChecked,
                    "CMS signature, certificate, revocation, and timestamp validation requires an explicit OfficeIMO.Security provider.",
                    profile));
                return CreatePartInfo(profile, partUri, contentType, relationshipType, length, false,
                    WordSignatureValidationState.NotChecked, WordSignatureValidationState.NotChecked,
                    WordSignatureValidationState.NotChecked, WordSignatureValidationState.NotChecked,
                    null, null, findings);
            }

            if (!TryExtractCms(encodedPart, options.CmsVerification.MaxEncodedBytes,
                    out byte[] cmsBytes, out string parseDetail)) {
                findings.Add(Finding("macro-signature-container-malformed", WordSignatureValidationState.Failed,
                    parseDetail, profile));
                return CreatePartInfo(profile, partUri, contentType, relationshipType, length, false,
                    WordSignatureValidationState.Failed, WordSignatureValidationState.NotChecked,
                    WordSignatureValidationState.NotChecked, WordSignatureValidationState.NotChecked,
                    null, null, findings);
            }

            CmsVerificationResult cms = operationBudget.CmsSession.Verify(
                cmsBytes,
                CertificateValidationPurpose.DocumentSigning);
            bool hasSingleSigner = cms.Signers.Count == 1;
            if (!hasSingleSigner) {
                findings.Add(Finding(
                    "macro-signature-signer-count-invalid",
                    WordSignatureValidationState.Failed,
                    "A VBA signature profile must contain exactly one CMS signer; the container declares " +
                    cms.Signers.Count + ".",
                    profile));
            }
            CmsSignerVerificationResult? signer = hasSingleSigner ? cms.Signers[0] : null;
            foreach (SecurityFinding finding in cms.Findings.Concat(cms.Signers.SelectMany(item => item.Findings))) {
                findings.Add(Finding(finding.Code, Map(finding.Severity), finding.Message, profile));
            }
            WordSignatureValidationState crypto = hasSingleSigner && cms.IsCryptographicallyValid
                ? WordSignatureValidationState.Passed
                : WordSignatureValidationState.Failed;
            WordSignatureValidationState chain = signer == null
                ? WordSignatureValidationState.NotPresent
                : Map(signer.CertificateValidation.ChainStatus);
            WordSignatureValidationState revocation = signer == null
                ? WordSignatureValidationState.NotPresent
                : Map(signer.CertificateValidation.RevocationStatus);
            WordSignatureValidationState timestamp = signer == null
                ? WordSignatureValidationState.NotPresent
                : Map(signer.TimestampStatus);
            return CreatePartInfo(profile, partUri, contentType, relationshipType, length, cms.Parsed,
                crypto, chain, revocation, timestamp, signer, cms.AuthenticodeIndirectData, findings);
        }

        private static WordMacroProjectSignaturePartInfo CreatePartInfo(
            WordMacroProjectSignatureProfile profile,
            string partUri,
            string contentType,
            string relationshipType,
            long length,
            bool cmsParsed,
            WordSignatureValidationState cryptographicStatus,
            WordSignatureValidationState chainStatus,
            WordSignatureValidationState revocationStatus,
            WordSignatureValidationState timestampStatus,
            CmsSignerVerificationResult? signer,
            AuthenticodeIndirectDataInfo? authenticode,
            IReadOnlyList<WordMacroProjectSignatureFinding> findings) {
            return new WordMacroProjectSignaturePartInfo(profile, partUri, relationshipType,
                contentType, length, cmsParsed, cryptographicStatus, chainStatus, revocationStatus,
                timestampStatus, signer?.Subject, signer?.Thumbprint, signer?.DigestAlgorithmOid,
                signer?.SignatureAlgorithmOid, authenticode?.DigestAlgorithmOid,
                authenticode?.Digest == null ? null : (byte[])authenticode.Digest.Clone(),
                signer?.SigningTime, signer?.TimestampTime, findings);
        }

        private static bool TryExtractCms(OfficePooledBytes encodedPart, long maxCmsBytes, out byte[] cms, out string detail) {
            const int digSigBlobHeaderLength = 8;
            const int digSigInfoSerializedHeaderLength = 36;
            cms = Array.Empty<byte>();
            detail = string.Empty;
            if (encodedPart.Length < digSigInfoSerializedHeaderLength) {
                detail = "The VBA signature part is shorter than DigSigInfoSerialized.";
                return false;
            }
            uint signatureLength = ReadUInt32(encodedPart.Array, 0);
            uint serializedSignatureOffset = ReadUInt32(encodedPart.Array, 4);
            if (serializedSignatureOffset < digSigBlobHeaderLength + digSigInfoSerializedHeaderLength) {
                detail = "The VBA signature CMS offset or length is outside the bounded signature part.";
                return false;
            }
            uint partSignatureOffset = serializedSignatureOffset - digSigBlobHeaderLength;
            if (signatureLength == 0 || signatureLength > maxCmsBytes ||
                partSignatureOffset > encodedPart.Length ||
                signatureLength > encodedPart.Length - partSignatureOffset) {
                detail = "The VBA signature CMS offset or length is outside the bounded signature part.";
                return false;
            }
            cms = new byte[signatureLength];
            Buffer.BlockCopy(encodedPart.Array, checked((int)partSignatureOffset), cms, 0, checked((int)signatureLength));
            return true;
        }

        private static void ValidateCmsOptions(CmsVerificationOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxEncodedBytes, nameof(options.MaxEncodedBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxContentBytes, nameof(options.MaxContentBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxSigners, nameof(options.MaxSigners));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxCertificates, nameof(options.MaxCertificates));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxTimestampTokens, nameof(options.MaxTimestampTokens));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxTimestampTokenBytes, nameof(options.MaxTimestampTokenBytes));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxTotalTimestampBytes, nameof(options.MaxTotalTimestampBytes));
        }

        private static uint ReadUInt32(byte[] bytes, int offset) =>
            (uint)(bytes[offset] | bytes[offset + 1] << 8 | bytes[offset + 2] << 16 | bytes[offset + 3] << 24);

        private static long GetBoundedPartLength(OfficeOpcPackage package, string partName, long maximum) {
            long length = package.GetPartLength(partName);
            if (length > maximum) throw new InvalidDataException("The package part exceeds its configured byte limit.");
            return length;
        }

        private static bool TryGetProfile(string relationshipType, out WordMacroProjectSignatureProfile profile) {
            if (string.Equals(relationshipType, LegacyRelationship, StringComparison.OrdinalIgnoreCase)) {
                profile = WordMacroProjectSignatureProfile.Legacy;
                return true;
            }
            if (string.Equals(relationshipType, AgileRelationship, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(relationshipType, AgileRelationshipCompatibility, StringComparison.OrdinalIgnoreCase)) {
                profile = WordMacroProjectSignatureProfile.Agile;
                return true;
            }
            if (string.Equals(relationshipType, V3Relationship, StringComparison.OrdinalIgnoreCase)) {
                profile = WordMacroProjectSignatureProfile.V3;
                return true;
            }
            profile = WordMacroProjectSignatureProfile.Unknown;
            return false;
        }

        private static string GetExpectedContentType(WordMacroProjectSignatureProfile profile) {
            switch (profile) {
                case WordMacroProjectSignatureProfile.Legacy: return LegacyContentType;
                case WordMacroProjectSignatureProfile.Agile: return AgileContentType;
                case WordMacroProjectSignatureProfile.V3: return V3ContentType;
                default: return "application/octet-stream";
            }
        }

        private static WordSignatureValidationState Map(SecurityValidationStatus status) {
            switch (status) {
                case SecurityValidationStatus.Valid: return WordSignatureValidationState.Passed;
                case SecurityValidationStatus.Invalid: return WordSignatureValidationState.Failed;
                case SecurityValidationStatus.NotPerformed: return WordSignatureValidationState.NotChecked;
                default: return WordSignatureValidationState.Unsupported;
            }
        }

        private static WordSignatureValidationState Map(SecurityFindingSeverity severity) =>
            severity == SecurityFindingSeverity.Error
                ? WordSignatureValidationState.Failed
                : WordSignatureValidationState.NotChecked;

        private static WordMacroProjectSignatureFinding Finding(
            string code,
            WordSignatureValidationState state,
            string message,
            WordMacroProjectSignatureProfile? profile = null) =>
            new WordMacroProjectSignatureFinding(code, state, message, profile);

        private static WordMacroProjectSignatureInfo Empty(
            string filePath,
            bool macroEnabled,
            IReadOnlyList<WordMacroProjectSignatureFinding> findings) =>
            new WordMacroProjectSignatureInfo(filePath, macroEnabled, false, null, null, null,
                Array.Empty<WordMacroProjectSignaturePartInfo>(), findings);

        private static WordMacroProjectSignatureInfo PartialOrEmpty(
            string filePath,
            bool macroEnabled,
            string? vbaUri,
            long? vbaLength,
            string? vbaHash,
            IReadOnlyList<WordMacroProjectSignatureFinding> findings) =>
            vbaUri == null
                ? Empty(filePath, macroEnabled, findings)
                : new WordMacroProjectSignatureInfo(filePath, macroEnabled, true, vbaUri,
                    vbaLength, vbaHash, Array.Empty<WordMacroProjectSignaturePartInfo>(), findings);

        private static string NormalizePath(string filePath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            return Path.GetFullPath(filePath);
        }

        private static bool IsInspectionException(Exception exception) =>
            exception is IOException || exception is InvalidDataException || exception is UnauthorizedAccessException ||
            exception is NotSupportedException || exception is ArgumentException || exception is OverflowException ||
            exception is System.Xml.XmlException || exception is System.Security.Cryptography.CryptographicException;

    }
}
