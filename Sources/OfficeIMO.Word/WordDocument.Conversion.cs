using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Word.Legacy;
using OfficeIMO.Word.LegacyDoc;
using OfficeIMO.Word.LegacyDoc.Model;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private static readonly string[] SupportedWordConversionExtensions = WordFormatCatalog.All
            .Select(format => format.Extension)
            .ToArray();

        /// <summary>
        /// Converts a Word file between DOC and DOCX and returns format and fidelity diagnostics.
        /// </summary>
        /// <param name="sourcePath">Path to the source DOC or DOCX file.</param>
        /// <param name="destinationPath">Path to the destination DOC or DOCX file.</param>
        /// <param name="options">Optional conversion policy settings.</param>
        /// <returns>The completed conversion result.</returns>
        internal static WordDocumentConversionResult Convert(
            string sourcePath,
            string destinationPath,
            WordDocumentConversionOptions? options = null) {
            return ConvertAsync(sourcePath, destinationPath, options).GetAwaiter().GetResult();
        }

        /// <summary>Asynchronously converts a Word file between DOC and DOCX.</summary>
        /// <param name="sourcePath">Path to the source DOC or DOCX file.</param>
        /// <param name="destinationPath">Path to the destination DOC or DOCX file.</param>
        /// <param name="options">Optional conversion policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>The completed conversion result.</returns>
        internal static async Task<WordDocumentConversionResult> ConvertAsync(
            string sourcePath,
            string destinationPath,
            WordDocumentConversionOptions? options = null,
            CancellationToken cancellationToken = default) {
            options ??= new WordDocumentConversionOptions();
            // Every branch takes these settings, including the visual fallback, which saves with options of its own.
            options.SaveOptions?.Validate();
            OfficeFileConversion.Paths paths = OfficeFileConversion.ValidatePaths(
                sourcePath,
                destinationPath,
                SupportedWordConversionExtensions,
                "Word document");

            using WordDocument document = await LoadWordConversionSourceAsync(paths.Source, options, cancellationToken).ConfigureAwait(false);
            if (options.Theme != null) document.ApplyTheme(options.Theme);
            WordFileFormat sourceFormat = document.SourceFormat;
            WordFileFormat destinationFormat = GetWordFormat(paths.Destination);
            OfficeFormatDescriptor sourceDescriptor = document.SourceFormatDescriptor;
            OfficeFormatDescriptor destinationDescriptor = WordFormatCatalog.GetByExtension(paths.Destination);
            OfficeCompatibilityMode compatibilityMode = GetCompatibilityMode(options);
            bool allowsLoss = AllowsLoss(options, compatibilityMode);
            List<OfficeConversionDiagnostic> diagnostics = CreateOfficeConversionDiagnostics(
                document,
                paths.Source,
                sourceDescriptor,
                destinationDescriptor,
                options,
                compatibilityMode,
                allowsLoss,
                out WordLegacyVisualFallbackPlan? visualFallback,
                out bool embedSourceCarrier);
            WordDocumentConversionResult assessment = CreateWordConversionResult(
                paths,
                sourceFormat,
                destinationFormat,
                sourceDescriptor,
                destinationDescriptor,
                diagnostics,
                compatibilityMode,
                outputCreated: false,
                replacedExistingFile: false);

            if (sourceDescriptor.Equals(destinationDescriptor)) {
                throw new WordDocumentConversionException(
                    OfficeConversionFailureReason.SameFormat,
                    assessment,
                    $"The source is already {sourceDescriptor.Id}. Convert requires a different concrete source and destination format.");
            }

            if (diagnostics.Any(diagnostic => diagnostic.RepresentsDataLoss
                    && diagnostic.CompatibilityState == OfficeCompatibilityState.Blocked)) {
                throw new WordDocumentConversionException(
                    OfficeConversionFailureReason.DataLossBlocked,
                    assessment,
                    $"Word conversion is blocked because {diagnostics.Count(diagnostic => diagnostic.RepresentsDataLoss && diagnostic.CompatibilityState == OfficeCompatibilityState.Blocked)} source feature(s) have no representation accepted by the selected compatibility policy. Inspect Result.Report.Compatibility or select an explicit fallback policy.");
            }

            if (assessment.Report.Compatibility.HasBlockedFeatures) {
                throw new WordDocumentConversionException(
                    OfficeConversionFailureReason.DestinationFeatureUnsupported,
                    assessment,
                    $"The document contains content that cannot be represented as {destinationDescriptor.Id} under {compatibilityMode}. Inspect Result.Report.Compatibility.Findings for the blocked feature.");
            }

            if (visualFallback != null && document.ResolveSavePassword(options.SaveOptions) != null) {
                // The visual fallback is written without encryption and may carry the complete source.
                throw new WordDocumentConversionException(
                    OfficeConversionFailureReason.DestinationFeatureUnsupported,
                    assessment,
                    "The visual compatibility fallback cannot be password-protected. Set SaveOptions.Password to null or choose a compatibility mode without the visual fallback.");
            }

            if (embedSourceCarrier && document.ResolveSavePassword(options.SaveOptions) != null) {
                // The source carrier is a clear-text compound stream, so it would expose the content the password protects.
                throw new WordDocumentConversionException(
                    OfficeConversionFailureReason.DestinationFeatureUnsupported,
                    assessment,
                    "A password-protected destination cannot carry the unencrypted source. Turn off EmbedSourceWhenLossy and PreservationOnly, or set SaveOptions.Password to null.");
            }

            OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict));

            if (File.Exists(paths.Destination)
                && options.FileConflict == OfficeFileConflictPolicy.Fail) {
                throw new WordDocumentConversionException(
                    OfficeConversionFailureReason.DestinationExists,
                    assessment,
                    $"The destination file '{paths.Destination}' already exists. Set FileConflict to Replace to replace it atomically.");
            }

            document.EnsureDestinationFileWritable(paths.Destination);

            OfficeFileConversion.EnsureDestinationDirectory(paths.Destination);
            string stagingPath = OfficeFileCommit.CreateStagingPath(paths.Destination);
            try {
                try {
                    bool requiresSourceBytes = visualFallback?.EmbedSource == true || embedSourceCarrier;
                    byte[]? sourceBytes = requiresSourceBytes
                        ? await OfficeFileConversion.ReadAllBytesAsync(paths.Source, cancellationToken).ConfigureAwait(false)
                        : null;
                    if (visualFallback != null) {
                        byte[] fallbackBytes = CreateLegacyVisualFallbackBytes(
                            visualFallback,
                            sourceDescriptor,
                            destinationDescriptor,
                            compatibilityMode,
                            paths.Source,
                            sourceBytes);
                        await OfficeFileCommit.WriteAllBytesAsync(
                            stagingPath,
                            fallbackBytes,
                            cancellationToken: cancellationToken).ConfigureAwait(false);
                    } else {
                        if (document.HasVbaProject && !destinationDescriptor.IsMacroEnabled && allowsLoss) {
                            document.RemoveVbaProject();
                        }
                        WordSaveOptions conversionSaveOptions = (options.SaveOptions ?? new WordSaveOptions()).WithLossPolicy(
                            allowsLoss ? OfficeConversionLossPolicy.Allow : OfficeConversionLossPolicy.Block);
                        await document.SaveAsync(stagingPath, conversionSaveOptions, cancellationToken).ConfigureAwait(false);
                        if (embedSourceCarrier) {
                            byte[] destinationBytes = await OfficeFileConversion.ReadAllBytesAsync(
                                stagingPath,
                                cancellationToken).ConfigureAwait(false);
                            byte[] carriedBytes = AttachWordSourceCarrier(
                                destinationBytes,
                                destinationDescriptor,
                                sourceDescriptor.Id,
                                Path.GetFileName(paths.Source),
                                compatibilityMode,
                                sourceBytes ?? throw new InvalidOperationException("Embedded-source conversion requires source bytes."));
                            await OfficeFileCommit.WriteAllBytesAsync(
                                stagingPath,
                                carriedBytes,
                                cancellationToken: cancellationToken).ConfigureAwait(false);
                        }
                    }
                } catch (Exception exception) when (exception is NotSupportedException or OfficeConversionException) {
                    diagnostics.Add(new OfficeConversionDiagnostic(
                        "word-destination-feature-unsupported",
                        OfficeConversionDiagnosticCategory.DestinationFormat,
                        OfficeConversionDiagnosticSeverity.Error,
                        exception.Message,
                        representsDataLoss: false));
                    throw new WordDocumentConversionException(
                        OfficeConversionFailureReason.DestinationFeatureUnsupported,
                        CreateWordConversionResult(paths, sourceFormat, destinationFormat, sourceDescriptor, destinationDescriptor, diagnostics, compatibilityMode, false, false),
                        $"The document contains content that cannot be written as {destinationFormat}. See Result.Report.Diagnostics for the specific unsupported feature.",
                        exception);
                }

                // The visual fallback and an embedded source are written outside the checked save.
                OfficeBoundedDocumentSave.EnsureWithinLimit(new FileInfo(stagingPath).Length, options.SaveOptions ?? new WordSaveOptions());
                bool replacesExistingFile = File.Exists(paths.Destination);
                try {
                    cancellationToken.ThrowIfCancellationRequested();
                    OfficeFileCommit.CommitTemporaryFile(
                        stagingPath,
                        paths.Destination,
                        OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict)));
                    stagingPath = string.Empty;
                } catch (IOException exception) when (
                    options.FileConflict == OfficeFileConflictPolicy.Fail
                    && File.Exists(paths.Destination)) {
                    throw new WordDocumentConversionException(
                        OfficeConversionFailureReason.DestinationExists,
                        assessment,
                        $"The destination file '{paths.Destination}' was created while conversion was running and was not replaced.",
                        exception);
                }

                return CreateWordConversionResult(paths, sourceFormat, destinationFormat, sourceDescriptor, destinationDescriptor, diagnostics, compatibilityMode, true, replacesExistingFile);
            } finally {
                OfficeFileCommit.DeleteIfExists(stagingPath);
            }
        }

        private static async Task<WordDocument> LoadWordConversionSourceAsync(
            string sourcePath,
            WordDocumentConversionOptions options,
            CancellationToken cancellationToken) {
            if (options.LoadOptions != null) {
                var captured = options.LoadOptions.Snapshot();
                captured.AccessMode = OfficeDocumentAccessMode.ReadWrite;
                captured.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
                captured.ReportUnsupportedContent = true;
                return await LoadAsync(sourcePath, captured, cancellationToken).ConfigureAwait(false);
            }

            if (options.LegacyDocImportOptions != null) {
                LegacyDocImportOptions importOptions = CreateConversionImportOptions(options.LegacyDocImportOptions);
                importOptions.Validate();
                byte[] signature = new byte[WordDocumentLoadRouting.SignatureLength];
                int signatureLength = 0;
                using (FileStream source = File.OpenRead(sourcePath)) {
                    while (signatureLength < signature.Length) {
                        int read = await source.ReadAsync(
                            signature,
                            signatureLength,
                            signature.Length - signatureLength,
                            cancellationToken).ConfigureAwait(false);
                        if (read == 0) break;
                        signatureLength += read;
                    }
                }
                if (signatureLength != signature.Length) {
                    Array.Resize(ref signature, signatureLength);
                }

                bool mayBeLegacyDoc = !WordDocumentLoadRouting.HasZipSignature(signature)
                    && (WordDocumentLoadRouting.HasOleCompoundSignature(signature)
                        || WordDocumentLoadRouting.HasLegacyDocExtension(sourcePath));
                if (mayBeLegacyDoc) {
                    byte[] sourceBytes;
                    using (FileStream source = File.OpenRead(sourcePath)) {
                        sourceBytes = await OfficeStreamReader.ReadAllBytesAsync(
                            source,
                            cancellationToken,
                            importOptions.MaxInputBytes).ConfigureAwait(false);
                    }
                    if (WordDocumentLoadRouting.IsLegacyDoc(sourceBytes, sourcePath)) {
                        return LoadLegacyDocFromNormalFlow(
                            sourceBytes,
                            sourcePath,
                            saveOnDispose: false,
                            readOnly: false,
                            importOptions: importOptions,
                            cancellationToken: cancellationToken);
                    }
                }
            }

            return await LoadAsync(
                sourcePath,
                new WordLoadOptions {
                    OverrideStyles = options.OverrideStyles,
                    PackageOptions = options.PackageOptions
                },
                cancellationToken).ConfigureAwait(false);
        }

        private static LegacyDocImportOptions CreateConversionImportOptions(LegacyDocImportOptions options) {
            return new LegacyDocImportOptions {
                MaxInputBytes = options.MaxInputBytes,
                InputLimitName = options.InputLimitName,
                MaxDecodedImageBytes = options.MaxDecodedImageBytes,
                MaxDecodedCharacters = options.MaxDecodedCharacters,
                // Conversion loss policy depends on complete unsupported-content discovery.
                ReportUnsupportedContent = true
            };
        }

        private static List<OfficeConversionDiagnostic> CreateOfficeConversionDiagnostics(
            WordDocument document,
            string sourcePath,
            OfficeFormatDescriptor detectedFormat,
            OfficeFormatDescriptor destinationFormat,
            WordDocumentConversionOptions options,
            OfficeCompatibilityMode compatibilityMode,
            bool allowsLoss,
            out WordLegacyVisualFallbackPlan? visualFallback,
            out bool embedSourceCarrier) {
            var diagnostics = new List<OfficeConversionDiagnostic>();
            bool preserveLossySource = allowsLoss
                && (options.EmbedSourceWhenLossy
                    || compatibilityMode == OfficeCompatibilityMode.PreservationOnly);
            OfficeFormatDescriptor declaredFormat = WordFormatCatalog.GetByExtension(sourcePath);
            if (!declaredFormat.Equals(detectedFormat)) {
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "word-source-extension-mismatch",
                    OfficeConversionDiagnosticCategory.SourceFormat,
                    OfficeConversionDiagnosticSeverity.Warning,
                    $"The source extension declares {declaredFormat.Id}, but its package declares {detectedFormat.Id}. Package content was used.",
                    representsDataLoss: false));
            }

            foreach (OfficeDiagnostic finding in document._xmlSourceDiagnostics) {
                diagnostics.Add(CreateWordDataLossDiagnostic(finding.Code, finding.Message,
                    compatibilityMode, preserveLossySource, OfficeCompatibilityImpacts.Semantic, finding.Location));
            }
            foreach (DocUnsupportedFeature feature in document.LegacyDocUnsupportedFeatures) {
                diagnostics.Add(CreateWordDataLossDiagnostic(
                    feature.Code,
                    feature.Description,
                    compatibilityMode,
                    preserveLossySource,
                    GetLegacyDocUnsupportedImpact(feature.Kind),
                    feature.EntryPath));
            }
            foreach (DocPreservedFeature feature in document.LegacyDocPreservedFeatures) {
                diagnostics.Add(CreateWordDataLossDiagnostic(
                    feature.Code,
                    feature.Description,
                    compatibilityMode,
                    preserveLossySource,
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Carrier
                        | OfficeCompatibilityImpacts.Editability));
            }
            foreach (DocCompoundFeature feature in document.LegacyDocCompoundFeatures) {
                diagnostics.Add(CreateWordDataLossDiagnostic(
                    feature.Code,
                    feature.Description,
                    compatibilityMode,
                    preserveLossySource,
                    GetLegacyDocCompoundImpact(feature.Kind),
                    feature.EntryPath));
            }

            if (document.HasVbaProject && !destinationFormat.IsMacroEnabled) {
                OfficeCompatibilityState macroState = GetWordGenericLossState(
                    compatibilityMode,
                    preserveLossySource);
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "word-vba-project-removed",
                    OfficeConversionDiagnosticCategory.DataLoss,
                    macroState == OfficeCompatibilityState.Blocked
                        ? OfficeConversionDiagnosticSeverity.Error
                        : OfficeConversionDiagnosticSeverity.Warning,
                    $"The source contains VBA, but {destinationFormat.Extension} cannot carry a VBA project.",
                    representsDataLoss: true,
                    macroState,
                    OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Security,
                    sourceLocation: "word/vbaProject.bin"));
            }

            if (detectedFormat.Generation == OfficeFormatGeneration.Modern) {
                WordSignatureInfo signatures = document.InspectSignatures();
                if (signatures.HasSignatures) {
                    bool signatureInvalidationAllowed = (options.SaveOptions?.SignatureMutationPolicy
                        ?? OfficeSignatureMutationPolicy.BlockSave) != OfficeSignatureMutationPolicy.BlockSave;
                    OfficeCompatibilityState signatureState = signatureInvalidationAllowed
                        ? GetWordGenericLossState(compatibilityMode, preserveLossySource)
                        : OfficeCompatibilityState.Blocked;
                    diagnostics.Add(new OfficeConversionDiagnostic(
                        "word-digital-signature-invalidated",
                        OfficeConversionDiagnosticCategory.DataLoss,
                        signatureState == OfficeCompatibilityState.Blocked
                            ? OfficeConversionDiagnosticSeverity.Error
                            : OfficeConversionDiagnosticSeverity.Warning,
                        signatureInvalidationAllowed
                            ? "Saving the converted package invalidates its existing digital signature. Signature markup may remain, but it must no longer be trusted."
                            : "The source carries digital-signature metadata and the configured save policy blocks conversion because rewriting the package can invalidate the signature.",
                        representsDataLoss: true,
                        signatureState,
                        OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier,
                        sourceLocation: "_xmlsignatures"));
                }
            }

            visualFallback = PlanLegacyVisualFallback(
                document,
                destinationFormat,
                compatibilityMode,
                options,
                diagnostics);

            bool hasBlockedFeature = diagnostics.Any(diagnostic =>
                diagnostic.CompatibilityState == OfficeCompatibilityState.Blocked);
            bool hasLossyFeature = diagnostics.Any(diagnostic => diagnostic.RepresentsDataLoss);
            embedSourceCarrier = visualFallback == null
                && preserveLossySource
                && !hasBlockedFeature
                && (compatibilityMode == OfficeCompatibilityMode.PreservationOnly || hasLossyFeature);
            if (visualFallback == null
                && !hasBlockedFeature
                && (hasLossyFeature || compatibilityMode == OfficeCompatibilityMode.PreservationOnly)) {
                AddWordSourceCarrierDiagnostic(
                    diagnostics,
                    embedSourceCarrier,
                    document.HasVbaProject);
            }

            return diagnostics
                .GroupBy(diagnostic => string.Join("\0", diagnostic.Code, diagnostic.Message, diagnostic.SourceLocation), StringComparer.Ordinal)
                .Select(group => group.First())
                .ToList();
        }

        private static OfficeConversionDiagnostic CreateWordDataLossDiagnostic(
            string code,
            string message,
            OfficeCompatibilityMode mode,
            bool embedSource,
            OfficeCompatibilityImpacts impact,
            string? sourceLocation = null) {
            OfficeCompatibilityState state = GetWordGenericLossState(mode, embedSource);
            return new OfficeConversionDiagnostic(
                code,
                OfficeConversionDiagnosticCategory.DataLoss,
                state == OfficeCompatibilityState.Blocked
                    ? OfficeConversionDiagnosticSeverity.Error
                    : OfficeConversionDiagnosticSeverity.Warning,
                message,
                representsDataLoss: true,
                state,
                impact,
                sourceLocation);
        }

        private static OfficeCompatibilityState GetWordGenericLossState(
            OfficeCompatibilityMode mode,
            bool embedSource) => mode switch {
                OfficeCompatibilityMode.BestEffort => embedSource
                    ? OfficeCompatibilityState.EmbeddedSource
                    : OfficeCompatibilityState.Dropped,
                OfficeCompatibilityMode.PreservationOnly => OfficeCompatibilityState.EmbeddedSource,
                _ => OfficeCompatibilityState.Blocked
            };

        private static OfficeCompatibilityImpacts GetLegacyDocUnsupportedImpact(
            DocUnsupportedFeatureKind kind) {
            OfficeCompatibilityImpacts impact = OfficeCompatibilityImpacts.Semantic
                | OfficeCompatibilityImpacts.Carrier
                | OfficeCompatibilityImpacts.Editability;
            if (kind is DocUnsupportedFeatureKind.VbaProject
                or DocUnsupportedFeatureKind.ActiveXControl
                or DocUnsupportedFeatureKind.OleObject
                or DocUnsupportedFeatureKind.EmbeddedPackage) {
                impact |= OfficeCompatibilityImpacts.Behavioral;
            }
            if (kind is DocUnsupportedFeatureKind.VbaProject
                or DocUnsupportedFeatureKind.ActiveXControl
                or DocUnsupportedFeatureKind.DigitalSignature) {
                impact |= OfficeCompatibilityImpacts.Security;
            }
            return impact;
        }

        private static OfficeCompatibilityImpacts GetLegacyDocCompoundImpact(
            DocCompoundFeatureKind kind) {
            OfficeCompatibilityImpacts impact = OfficeCompatibilityImpacts.Semantic
                | OfficeCompatibilityImpacts.Carrier
                | OfficeCompatibilityImpacts.Editability;
            if (kind is DocCompoundFeatureKind.VbaProject
                or DocCompoundFeatureKind.ActiveXControl
                or DocCompoundFeatureKind.OleObject
                or DocCompoundFeatureKind.EmbeddedPackage) {
                impact |= OfficeCompatibilityImpacts.Behavioral;
            }
            if (kind is DocCompoundFeatureKind.VbaProject
                or DocCompoundFeatureKind.ActiveXControl
                or DocCompoundFeatureKind.DigitalSignature) {
                impact |= OfficeCompatibilityImpacts.Security;
            }
            return impact;
        }

        private static WordDocumentConversionResult CreateWordConversionResult(
            OfficeFileConversion.Paths paths,
            WordFileFormat sourceFormat,
            WordFileFormat destinationFormat,
            OfficeFormatDescriptor sourceDescriptor,
            OfficeFormatDescriptor destinationDescriptor,
            IReadOnlyList<OfficeConversionDiagnostic> diagnostics,
            OfficeCompatibilityMode compatibilityMode,
            bool outputCreated,
            bool replacedExistingFile) {
            return new WordDocumentConversionResult(
                paths.Source,
                paths.Destination,
                sourceFormat,
                destinationFormat,
                sourceDescriptor,
                destinationDescriptor,
                diagnostics.ToArray(),
                compatibilityMode,
                outputCreated,
                replacedExistingFile);
        }

        private static OfficeCompatibilityMode GetCompatibilityMode(WordDocumentConversionOptions options) {
            if (options.CompatibilityMode != OfficeCompatibilityMode.StrictNative) return options.CompatibilityMode;
            return options.LossPolicy == OfficeConversionLossPolicy.Allow
                ? OfficeCompatibilityMode.BestEffort
                : OfficeCompatibilityMode.StrictNative;
        }

        private static bool AllowsLoss(
            WordDocumentConversionOptions options,
            OfficeCompatibilityMode mode) => options.LossPolicy == OfficeConversionLossPolicy.Allow
            || mode == OfficeCompatibilityMode.PreferEditable
            || mode == OfficeCompatibilityMode.PreferVisual
            || mode == OfficeCompatibilityMode.BestEffort
            || mode == OfficeCompatibilityMode.PreservationOnly;

        private static WordFileFormat GetWordFormat(string path) {
            return WordDocumentLoadRouting.HasLegacyDocExtension(path)
                ? WordFileFormat.Doc
                : WordFileFormat.Docx;
        }
    }
}
