using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Security;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Inspects package-level digital-signature metadata without copying the encoded package or validating digests and cryptographic trust.
        /// Use <see cref="ValidateSignatures(IOfficeSecurityProvider, WordSignatureValidationOptions?)"/> for transform-aware digest and trust validation.
        /// </summary>
        public WordSignatureInfo InspectSignatures() {
            if (_ownedModel is { } model) {
                OfficeIMO.Security.OfficePackageSignatureInfo owned = OfficePackageSignatureService.Inspect(model.CurrentBytes(),
                    new OfficePackageSignatureInspectionOptions { VerifyDigests = false });
                return CreateWordSignatureInfo(owned, hasLiveOrigin: model.HasPackageSignatureMarkup, ApplicationProperties.HasDigitalSignatureMetadata);
            }

            using var snapshot = new MemoryStream();
            using (WordPackageSnapshot.Clone(_wordprocessingDocument, snapshot)) { }
            OfficeIMO.Security.OfficePackageSignatureInfo shared = OfficePackageSignatureService.Inspect(
                snapshot.ToArray(), new OfficePackageSignatureInspectionOptions { VerifyDigests = false });
            return CreateWordSignatureInfo(shared,
                _wordprocessingDocument.DigitalSignatureOriginPart != null,
                ApplicationProperties.HasDigitalSignatureMetadata);
        }

        private static WordSignatureInfo CreateWordSignatureInfo(
            OfficeIMO.Security.OfficePackageSignatureInfo shared,
            bool hasLiveOrigin,
            bool hasLiveApplicationMetadata) {
            const string signatureContentType =
                "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
            WordSignaturePartInfo[] parts = shared.SignatureParts.Select(part =>
                new WordSignaturePartInfo(
                    part.Uri,
                    signatureContentType,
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
                        MapSharedSignatureState(reference.DigestVerificationStatus),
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

        private static WordSignatureValidationState MapSharedSignatureState(
            OfficePackageSignatureValidationState state) => state switch {
                OfficePackageSignatureValidationState.Passed => WordSignatureValidationState.Passed,
                OfficePackageSignatureValidationState.Failed => WordSignatureValidationState.Failed,
                OfficePackageSignatureValidationState.Unsupported => WordSignatureValidationState.Unsupported,
                _ => WordSignatureValidationState.NotChecked
            };

        /// <summary>
        /// Validates package structure, transform-aware OPC digests, XML signature math, signer trust,
        /// revocation, and timestamps through an explicitly supplied security provider.
        /// </summary>
        /// <param name="securityProvider">Cryptographic provider supplied by the caller, typically <c>OfficeSecurityProvider.Default</c>.</param>
        /// <param name="options">Trust, revocation, timestamp, and resource policy.</param>
        public WordSignatureValidationReport ValidateSignatures(
            IOfficeSecurityProvider securityProvider,
            WordSignatureValidationOptions? options = null) {
            ArgumentNullException.ThrowIfNull(securityProvider);
            options ??= new WordSignatureValidationOptions();
            OfficePackageSignatureValidator.ValidateOptions(options);
            try {
                return WithEncodedSignatureSource(source => {
                    using var original = new WordSignatureParts(source, options.MaxPackageParts, options.MaxPartBytes);
                    WordSignatureParts.Part? origin = original.Origin;
                    if (origin != null && _ownedModel is { HasPackageSignatureMarkup: false } removed) {
                        bool hasApplicationMetadata = ReadPendingApplicationProperties(removed, options.MaxPartBytes) is { } pendingApplication
                            ? ReadCurrentApplicationSignatureMetadata(pendingApplication, options.MaxPartBytes)
                            : removed.HasApplicationSignatureMetadata;
                        var details = hasApplicationMetadata
                            ? new[] { "Extended application properties advertise digital signature metadata." }
                            : Array.Empty<string>();
                        return WordSignatureValidationReport.From(new WordSignatureInfo(false, null, null, hasApplicationMetadata,
                            Array.Empty<WordSignaturePartInfo>(), Array.Empty<string>(), details));
                    }
                    if (origin == null || !origin.XmlSignatureParts.Any()) {
                        Func<bool>? readCurrentApplicationMetadata = null;
                        if (_ownedModel is { } owned && ReadPendingApplicationProperties(owned, options.MaxPartBytes) is { } pending) {
                            readCurrentApplicationMetadata = () => ReadCurrentApplicationSignatureMetadata(pending, options.MaxPartBytes);
                        } else if (_wordprocessingDocumentValue != null) {
                            readCurrentApplicationMetadata = () => ReadCurrentApplicationSignatureMetadata(options.MaxPartBytes);
                        }
                        return WordSignatureValidationReport.From(WordSignatureInspector.Inspect(original, options,
                            verifyDigests: false, readCurrentApplicationMetadata: readCurrentApplicationMetadata));
                    }
                    if (origin.XmlSignatureParts.Skip(options.MaxSignatureParts).Any()) {
                        var bounded = new WordSignatureInfo(
                            true, origin.Uri, originRelationshipId: null, original.HasApplicationMetadata,
                            Array.Empty<WordSignaturePartInfo>(), Array.Empty<string>(),
                            new[] { "Digital-signature inspection stopped before parsing because the signature-part count exceeded policy." });
                        return WordSignatureValidationReport.WithValidationFailure(WordSignatureValidationReport.From(bounded),
                            "signature-resource-limit-exceeded", "The package contains more than " + options.MaxSignatureParts + " XML signature parts.");
                    }

                    byte[] packageBytes;
                    try {
                        packageBytes = _ownedModel is { } model
                            ? CreateOwnedSignatureValidationSnapshot(model, options)
                            : CreateSignatureValidationSnapshot(options);
                        if (packageBytes.LongLength > options.MaxPackageBytes) {
                            throw new InvalidDataException("The current OPC package exceeds the " + options.MaxPackageBytes + " byte validation limit.");
                        }
                    } catch (SignatureValidationSnapshotResourceException exception) {
                        var bounded = new WordSignatureInfo(
                            true, origin.Uri, originRelationshipId: null, original.HasApplicationMetadata,
                            Array.Empty<WordSignaturePartInfo>(), Array.Empty<string>(), new[] { exception.Message });
                        return WordSignatureValidationReport.WithValidationFailure(
                            WordSignatureValidationReport.From(bounded), "signature-resource-limit-exceeded", exception.Message);
                    } catch (InvalidDataException exception) {
                        return WordSignatureValidationReport.WithValidationFailure(
                            WordSignatureValidationReport.From(WordSignatureInspector.Inspect(original, options, verifyDigests: false)),
                            "package-byte-limit-exceeded", exception.Message);
                    }

                    using var current = new WordSignatureParts(packageBytes, options.MaxPackageParts, options.MaxPartBytes, securityProvider);
                    WordSignatureInfo inspection = WordSignatureInspector.Inspect(current, options);
                    WordSignatureValidationReport structural = WordSignatureValidationReport.From(inspection);
                    if (inspection.InspectionResourceLimitExceeded) {
                        return WordSignatureValidationReport.WithValidationFailure(structural, "signature-resource-limit-exceeded",
                            inspection.UnsupportedDetails.FirstOrDefault() ?? "Digital-signature inspection stopped at the configured package resource limit.");
                    }
                    if (!inspection.HasSignatures || current.Origin == null) return structural;
                    try {
                        return WordSignatureValidationReport.WithCryptographicValidation(structural,
                            OfficePackageSignatureValidator.Validate(current, inspection, securityProvider, options));
                    } catch (InvalidDataException exception) {
                        return WordSignatureValidationReport.WithValidationFailure(structural, "signature-resource-limit-exceeded", exception.Message);
                    }
                });
            } catch (OfficePackageSignatureResourceLimitException exception) {
                return WordSignatureValidationReport.WithValidationFailure(
                    WordSignatureValidationReport.From(new WordSignatureInfo(
                        false, null, null, false, Array.Empty<WordSignaturePartInfo>(),
                        new[] { exception.Message }, Array.Empty<string>(), inspectionResourceLimitExceeded: true)),
                    "signature-resource-limit-exceeded", exception.Message);
            }
        }

        private byte[] CreateOwnedSignatureValidationSnapshot(WordPackageModel model, WordSignatureValidationOptions options) {
            if (model.SourceBytes.LongLength > options.MaxPackageBytes)
                throw new InvalidDataException("The current OPC package exceeds the " + options.MaxPackageBytes + " byte validation limit.");
            if (FileOpenAccess == FileAccess.Read) return model.EncodedSourceBytes;

            int count = 0;
            long pendingBytes = 0;
            foreach (string part in model.Package.PartNames) {
                EnsureSignatureSnapshotPartCount(++count, 0, options.MaxPackageParts);
                using var pending = new SignatureValidationPartWriteStream(Stream.Null, options.MaxPartBytes, part);
                if (model.Package.TryWritePendingPart(part, pending))
                    ReserveSignatureSnapshotPayload(ref pendingBytes, pending.Length, options.MaxTotalDigestBytes, new Uri(part, UriKind.Relative));
            }

            foreach (WordPartView part in WordPackageView.For(this).EnumerateParts(int.MaxValue)) {
                if (model.Package.TryGetUnchangedPartLength(part.PartName, out long length) && length > options.MaxPartBytes)
                    throw new SignatureValidationSnapshotResourceException("The current package part " + part.PartName +
                        " exceeds the " + options.MaxPartBytes + " byte validation limit.");
            }
            if (!model.IsChanged) return model.EncodedSourceBytes;

            using var snapshot = new SignatureValidationSnapshotMemoryStream(options.MaxPackageBytes);
            model.Package.Save(snapshot, outputParts: null, prepareLargeParts: false);
            return snapshot.ToArray();
        }

        /// <summary>
        /// The application properties when they differ from the part as it was loaded, edited or replaced, or null when
        /// they don't. A replacement is read within <paramref name="maxPartBytes"/>.
        /// </summary>
        private static OfficeXmlTree? ReadPendingApplicationProperties(WordPackageModel model, long maxPartBytes) {
            string? part = model.ApplicationPropertiesPartName;
            if (part == null) return null;
            if (model.Package.GetParsedXml(part) is { IsChanged: true } edited) return edited;
            try {
                using var pending = new MemoryStream();
                using (var bounded = new SignatureValidationPartWriteStream(pending, maxPartBytes, part)) {
                    if (!model.Package.TryWritePendingPart(part, bounded)) return null;
                }
                return OfficeXmlTree.Parse(pending.GetBuffer(), (int)pending.Length, model.Package.Namespaces);
            } catch (SignatureValidationSnapshotResourceException exception) {
                throw new OfficePackageSignatureResourceLimitException(exception.Message);
            }
        }

        private bool ReadCurrentApplicationSignatureMetadata(OfficeXmlTree properties, long maxPartBytes) {
            try {
                // Check the size of the live part as it would be saved without buffering the serialized XML.
                using var output = new SignatureValidationPartWriteStream(Stream.Null, maxPartBytes, _ownedModel?.ApplicationPropertiesPartName);
                var writer = new OfficeXmlUtf8Writer { Target = output };
                properties.WriteTo(writer);
                writer.Flush();
                return properties.FindChild(properties.Root, OfficeXmlNamespaces.ExtendedProperties, "DigSig") != OfficeXmlTree.NoNode;
            } catch (SignatureValidationSnapshotResourceException exception) {
                throw new OfficePackageSignatureResourceLimitException(exception.Message);
            }
        }

        private bool ReadCurrentApplicationSignatureMetadata(long maxPartBytes) {
            if (_wordprocessingDocumentValue?.ExtendedFilePropertiesPart is not { } part) return false;
            try {
                byte[] content = ReadCurrentSignatureSnapshotPart(part, maxPartBytes);
                return WordSignatureParts.ReadApplicationMetadata(
                    new OfficeXmlPullReader(content, content.Length, processMarkupCompatibility: false));
            } catch (SignatureValidationSnapshotResourceException exception) {
                throw new OfficePackageSignatureResourceLimitException(exception.Message);
            }
        }

        private T WithEncodedSignatureSource<T>(Func<Stream, T> action) {
            if (_ownedModel is { } model) {
                using var input = new MemoryStream(model.EncodedSourceBytes, writable: false);
                return action(input);
            }
            Stream inputStream = _ownedPackageStream
                ?? throw new InvalidDataException("The current OPC package has no encoded package stream available for validation.");
            long position = inputStream.Position;
            try {
                inputStream.Position = 0;
                return action(inputStream);
            } finally {
                inputStream.Position = position;
            }
        }

        /// <summary>
        /// Signs a saved DOCX package using the cross-platform OPC XML-signature engine and throws when signing cannot be completed and cryptographically verified.
        /// </summary>
        /// <param name="filePath">Path to the DOCX package to sign.</param>
        /// <param name="securityProvider">Cryptographic provider supplied by the optional OfficeIMO.Security package.</param>
        /// <param name="certificate">Certificate with a private key used for signing.</param>
        /// <param name="options">Optional package-signing settings.</param>
        /// <returns>A signing result with structural, cryptographic, digest, and certificate-policy validation readback.</returns>
        public static WordPackageSigningResult SignPackage(
            string filePath,
            IOfficeSecurityProvider securityProvider,
            X509Certificate2 certificate,
            WordPackageSigningOptions? options = null) {
            return RequireSuccessfulSigningReadback(TrySignPackage(filePath, securityProvider, certificate, options));
        }

        /// <summary>
        /// Resolves a signing certificate by thumbprint from the certificate store, signs a saved DOCX package, and throws when signing cannot be completed and cryptographically verified.
        /// </summary>
        /// <param name="filePath">Path to the DOCX package to sign.</param>
        /// <param name="securityProvider">Cryptographic provider supplied by the optional OfficeIMO.Security package.</param>
        /// <param name="certificateThumbprint">Certificate thumbprint to locate.</param>
        /// <param name="certificateOptions">Optional certificate-store lookup settings.</param>
        /// <param name="signingOptions">Optional package-signing settings.</param>
        /// <returns>A signing result with structural, cryptographic, digest, and certificate-policy validation readback.</returns>
        public static WordPackageSigningResult SignPackage(
            string filePath,
            IOfficeSecurityProvider securityProvider,
            string certificateThumbprint,
            WordPackageCertificateStoreOptions? certificateOptions = null,
            WordPackageSigningOptions? signingOptions = null) {
            return RequireSuccessfulSigningReadback(TrySignPackage(
                filePath,
                securityProvider,
                certificateThumbprint,
                certificateOptions,
                signingOptions));
        }

        private static WordPackageSigningResult RequireSuccessfulSigningReadback(WordPackageSigningResult result) {
            if (!result.CreatedSignatureReadbackSucceeded) throw new WordPackageSigningException(result);
            return result;
        }

        /// <summary>
        /// Attempts to sign a saved DOCX package and returns a report instead of throwing for unsupported platforms or signing failures.
        /// </summary>
        /// <param name="filePath">Path to the DOCX package to sign.</param>
        /// <param name="securityProvider">Cryptographic provider supplied by the optional OfficeIMO.Security package.</param>
        /// <param name="certificate">Certificate with a private key used for signing.</param>
        /// <param name="options">Optional package-signing settings.</param>
        /// <returns>A signing result with details and validation readback when available.</returns>
        public static WordPackageSigningResult TrySignPackage(
            string filePath,
            IOfficeSecurityProvider securityProvider,
            X509Certificate2 certificate,
            WordPackageSigningOptions? options = null) {
            ArgumentNullException.ThrowIfNull(securityProvider);
            WordPackageSigningOptions effectiveOptions = options ?? new WordPackageSigningOptions();
            WordSignatureValidationReport? validationReport = null;
            string? createdSignaturePartUri = null;
            OfficePackageSigningOptions packageOptions = effectiveOptions.ToPackageOptions();
            packageOptions.ValidateBeforeCommit = (stagingPath, signaturePartUri, signatureCount) => {
                createdSignaturePartUri = signaturePartUri;
                using WordDocument document = Load(stagingPath, CreateSigningReadbackLoadOptions(effectiveOptions));
                validationReport = document.ValidateSignatures(
                    securityProvider,
                    CreateSigningReadbackOptions(effectiveOptions, signatureCount));
                WordSignaturePartValidationResult? createdSignature = validationReport.Signatures.FirstOrDefault(signature =>
                    string.Equals(signature.SignaturePart.Uri, signaturePartUri, StringComparison.OrdinalIgnoreCase));
                if (WordPackageSigningResult.IsCreatedSignatureValidationSuccessful(createdSignature)) return null;

                string detail = validationReport.Findings.FirstOrDefault()
                    ?? "The created signature was missing or failed cryptographic or package-reference digest validation.";
                return "The created package signature failed validation readback before atomic commit: " + detail;
            };
            OfficePackageSigningResult packageResult = OfficePackageSignatureWriter.Sign(
                filePath,
                certificate,
                securityProvider,
                packageOptions);

            return new WordPackageSigningResult(packageResult, validationReport, createdSignaturePartUri);
        }

        internal static WordLoadOptions CreateSigningReadbackLoadOptions(
            WordPackageSigningOptions signingOptions) => new WordLoadOptions {
                AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly,
                MaxInputBytes = signingOptions.MaxPackageBytes
            };

        internal static WordSignatureValidationOptions CreateSigningReadbackOptions(
            WordPackageSigningOptions signingOptions,
            int signatureCount) {
            return new WordSignatureValidationOptions {
                MaxSignatureParts = Math.Max(32, signatureCount),
                MaxPackageBytes = signingOptions.MaxPackageBytes,
                MaxPackageParts = signingOptions.MaxPackageParts,
                MaxPartBytes = signingOptions.MaxPartBytes,
                MaxSignedReferences = signingOptions.MaxSignedReferences,
                MaxTotalDigestBytes = signingOptions.MaxTotalDigestBytes,
                MaxSignatureBytes = signingOptions.MaxSignatureBytes,
                MaxCertificates = signingOptions.MaxCertificates,
                MaxCertificateBytes = signingOptions.MaxCertificateBytes,
                MaxTotalCertificateBytes = Math.Max(
                    WordSignatureValidationOptions.DefaultMaxTotalCertificateBytes,
                    MultiplyLimit(signingOptions.MaxTotalCertificateBytes, Math.Max(1, signatureCount)))
            };
        }

        private static long MultiplyLimit(long value, int multiplier) =>
            value > long.MaxValue / multiplier ? long.MaxValue : value * multiplier;

        /// <summary>
        /// Attempts to resolve a signing certificate by thumbprint from the certificate store and sign a saved DOCX package.
        /// </summary>
        /// <param name="filePath">Path to the DOCX package to sign.</param>
        /// <param name="securityProvider">Cryptographic provider supplied by the optional OfficeIMO.Security package.</param>
        /// <param name="certificateThumbprint">Certificate thumbprint to locate.</param>
        /// <param name="certificateOptions">Optional certificate-store lookup settings.</param>
        /// <param name="signingOptions">Optional package-signing settings.</param>
        /// <returns>A signing result with details and validation readback when available.</returns>
        public static WordPackageSigningResult TrySignPackage(
            string filePath,
            IOfficeSecurityProvider securityProvider,
            string certificateThumbprint,
            WordPackageCertificateStoreOptions? certificateOptions = null,
            WordPackageSigningOptions? signingOptions = null) {
            string fullPath = string.IsNullOrWhiteSpace(filePath)
                ? filePath ?? string.Empty
                : Path.GetFullPath(filePath);

            if (!TryResolveSigningCertificate(certificateThumbprint, certificateOptions, out X509Certificate2? certificate, out string detail)) {
                return WordPackageSigningResult.Failed(fullPath, isSupported: true, new[] { detail });
            }

            using (certificate) {
                return TrySignPackage(fullPath, securityProvider, certificate!, signingOptions);
            }
        }

        private static bool TryResolveSigningCertificate(
            string certificateThumbprint,
            WordPackageCertificateStoreOptions? options,
            out X509Certificate2? certificate,
            out string detail) {
            certificate = null;
            options ??= new WordPackageCertificateStoreOptions();

            if (!TryNormalizeCertificateThumbprint(certificateThumbprint, out string normalizedThumbprint, out string validationDetail)) {
                detail = validationDetail;
                return false;
            }

            if (string.IsNullOrWhiteSpace(normalizedThumbprint)) {
                detail = "A certificate thumbprint is required.";
                return false;
            }

            try {
                using var store = new X509Store(options.StoreName, options.StoreLocation);
                store.Open(OpenFlags.ReadOnly | OpenFlags.OpenExistingOnly);
                X509Certificate2Collection matches = store.Certificates.Find(
                    X509FindType.FindByThumbprint,
                    normalizedThumbprint,
                    !options.IncludeInvalidCertificates);

                X509Certificate2? match = matches
                    .OfType<X509Certificate2>()
                    .FirstOrDefault(item => !options.RequirePrivateKey || item.HasPrivateKey);
                if (match == null) {
                    detail = "Certificate thumbprint " + normalizedThumbprint + " was not found in "
                        + options.StoreLocation + "\\" + options.StoreName
                        + (options.RequirePrivateKey ? " with an accessible private key." : ".");
                    return false;
                }

                certificate = new X509Certificate2(match);
                detail = "Resolved signing certificate from " + options.StoreLocation + "\\" + options.StoreName + ".";
                return true;
            } catch (Exception ex) when (ex is CryptographicException || ex is PlatformNotSupportedException || ex is UnauthorizedAccessException) {
                detail = "Certificate store lookup failed for " + options.StoreLocation + "\\" + options.StoreName + ": " + ex.Message;
                return false;
            }
        }

        private static bool TryNormalizeCertificateThumbprint(string? thumbprint, out string normalizedThumbprint, out string detail) {
            normalizedThumbprint = string.Empty;
            detail = string.Empty;
            if (string.IsNullOrWhiteSpace(thumbprint)) {
                return true;
            }

            string value = thumbprint!;
            var chars = new List<char>(value.Length);
            foreach (char character in value) {
                if (Uri.IsHexDigit(character)) {
                    chars.Add(char.ToUpperInvariant(character));
                } else if (char.IsWhiteSpace(character) || character == ':' || character == '-') {
                    continue;
                } else {
                    detail = "Certificate thumbprint contains invalid character '" + character + "'.";
                    return false;
                }
            }

            normalizedThumbprint = new string(chars.ToArray());
            return true;
        }
    }
}
