using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Legacy;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static readonly string[] SupportedExcelConversionExtensions = ExcelFormatCatalog.All
            .Select(format => format.Extension)
            .ToArray();

        /// <summary>
        /// Converts an Excel file between XLS and XLSX and returns format and fidelity diagnostics.
        /// </summary>
        /// <param name="sourcePath">Path to the source XLS or XLSX file.</param>
        /// <param name="destinationPath">Path to the destination XLS or XLSX file.</param>
        /// <param name="options">Optional conversion policy settings.</param>
        /// <returns>The completed conversion result.</returns>
        internal static ExcelDocumentConversionResult Convert(
            string sourcePath,
            string destinationPath,
            ExcelDocumentConversionOptions? options = null) {
            return ConvertAsync(sourcePath, destinationPath, options).GetAwaiter().GetResult();
        }

        /// <summary>Asynchronously converts an Excel file between XLS and XLSX.</summary>
        /// <param name="sourcePath">Path to the source XLS or XLSX file.</param>
        /// <param name="destinationPath">Path to the destination XLS or XLSX file.</param>
        /// <param name="options">Optional conversion policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>The completed conversion result.</returns>
        internal static async Task<ExcelDocumentConversionResult> ConvertAsync(
            string sourcePath,
            string destinationPath,
            ExcelDocumentConversionOptions? options = null,
            CancellationToken cancellationToken = default) {
            options ??= new ExcelDocumentConversionOptions();
            // Every branch takes these settings, including the visual fallback, which saves with options of its own.
            options.SaveOptions?.Validate();
            OfficeFileConversion.Paths paths = OfficeFileConversion.ValidatePaths(
                sourcePath,
                destinationPath,
                SupportedExcelConversionExtensions,
                "Excel workbook");

            using ExcelDocument document = await LoadExcelConversionSourceAsync(paths.Source, options, cancellationToken).ConfigureAwait(false);
            ExcelFileFormat sourceFormat = document.SourceFormat;
            ExcelFileFormat destinationFormat = GetExcelFormat(paths.Destination);
            OfficeFormatDescriptor sourceDescriptor = document.SourceFormatDescriptor;
            OfficeFormatDescriptor destinationDescriptor = ExcelFormatCatalog.GetByExtension(paths.Destination);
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
                out ExcelVisualFallbackPlan? visualFallback,
                out bool embedSourceCarrier);
            ExcelDocumentConversionResult assessment = CreateExcelConversionResult(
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
                throw new ExcelDocumentConversionException(
                    OfficeConversionFailureReason.SameFormat,
                    assessment,
                    $"The source is already {sourceDescriptor.Id}. Convert requires a different concrete source and destination format.");
            }

            if (diagnostics.Any(diagnostic => diagnostic.RepresentsDataLoss
                    && diagnostic.CompatibilityState == OfficeCompatibilityState.Blocked)) {
                throw new ExcelDocumentConversionException(
                    OfficeConversionFailureReason.DataLossBlocked,
                    assessment,
                    $"Excel conversion is blocked because {diagnostics.Count(diagnostic => diagnostic.RepresentsDataLoss && diagnostic.CompatibilityState == OfficeCompatibilityState.Blocked)} source feature(s) have no representation accepted by the selected compatibility policy. Inspect Result.Report.Compatibility or select an explicit fallback policy.");
            }

            if (assessment.Report.Compatibility.HasBlockedFeatures) {
                throw new ExcelDocumentConversionException(
                    OfficeConversionFailureReason.DestinationFeatureUnsupported,
                    assessment,
                    $"The requested destination {destinationDescriptor.Id} is classified but is not a supported native write target. Inspect Result.Report.Compatibility for details.");
            }

            if (visualFallback != null && document.ResolveSavePassword(options.SaveOptions) != null) {
                // The visual fallback is written without encryption and may carry the complete source.
                throw new ExcelDocumentConversionException(
                    OfficeConversionFailureReason.DestinationFeatureUnsupported,
                    assessment,
                    "The visual compatibility fallback cannot be password-protected. Set SaveOptions.Password to null or choose a compatibility mode without the visual fallback.");
            }

            if (embedSourceCarrier && document.ResolveSavePassword(options.SaveOptions) != null) {
                // The source carrier is a clear-text compound stream, so it would expose the content the password protects.
                throw new ExcelDocumentConversionException(
                    OfficeConversionFailureReason.DestinationFeatureUnsupported,
                    assessment,
                    "A password-protected destination cannot carry the unencrypted source. Turn off EmbedSourceWhenLossy and PreservationOnly, or set SaveOptions.Password to null.");
            }

            OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict));

            if (File.Exists(paths.Destination)
                && options.FileConflict == OfficeFileConflictPolicy.Fail) {
                throw new ExcelDocumentConversionException(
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
                        byte[] fallbackBytes = CreateExcelVisualFallbackBytes(
                            visualFallback,
                            sourceDescriptor,
                            destinationDescriptor,
                            compatibilityMode,
                            options,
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
                        ExcelSaveOptions conversionSaveOptions = (options.SaveOptions ?? new ExcelSaveOptions()).WithLossPolicy(
                            allowsLoss ? OfficeConversionLossPolicy.Allow : OfficeConversionLossPolicy.Block);
                        await document.SaveAsync(stagingPath, conversionSaveOptions, cancellationToken).ConfigureAwait(false);
                        if (embedSourceCarrier) {
                            byte[] destinationBytes = await OfficeFileConversion.ReadAllBytesAsync(stagingPath, cancellationToken).ConfigureAwait(false);
                            byte[] carriedBytes = AttachExcelSourceCarrier(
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
                        "excel-destination-feature-unsupported",
                        OfficeConversionDiagnosticCategory.DestinationFormat,
                        OfficeConversionDiagnosticSeverity.Error,
                        exception.Message,
                        representsDataLoss: false));
                    throw new ExcelDocumentConversionException(
                        OfficeConversionFailureReason.DestinationFeatureUnsupported,
                        CreateExcelConversionResult(paths, sourceFormat, destinationFormat, sourceDescriptor, destinationDescriptor, diagnostics, compatibilityMode, false, false),
                        $"The workbook contains content that cannot be written as {destinationFormat}. See Result.Report.Diagnostics for the specific unsupported feature.",
                        exception);
                }

                // An embedded source is attached after the save checked its own output.
                EnsureWithinOutputLimit(new FileInfo(stagingPath).Length, options.SaveOptions);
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
                    throw new ExcelDocumentConversionException(
                        OfficeConversionFailureReason.DestinationExists,
                        assessment,
                        $"The destination file '{paths.Destination}' was created while conversion was running and was not replaced.",
                        exception);
                }

                return CreateExcelConversionResult(paths, sourceFormat, destinationFormat, sourceDescriptor, destinationDescriptor, diagnostics, compatibilityMode, true, replacesExistingFile);
            } finally {
                OfficeFileCommit.DeleteIfExists(stagingPath);
            }
        }

        private static async Task<ExcelDocument> LoadExcelConversionSourceAsync(
            string sourcePath,
            ExcelDocumentConversionOptions options,
            CancellationToken cancellationToken) {
            if (options.LoadOptions != null) {
                var captured = options.LoadOptions.Snapshot();
                captured.AccessMode = OfficeDocumentAccessMode.ReadWrite;
                captured.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
                captured.ReportUnsupportedContent = true;
                return await LoadAsync(sourcePath, captured, cancellationToken).ConfigureAwait(false);
            }

            if (options.LegacyXlsImportOptions != null) {
                using var sourceStream = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.Read,
                    8192, FileOptions.Asynchronous | FileOptions.SequentialScan);
                byte[] sourceBytes = await OfficeStreamReader.ReadAllBytesAsync(sourceStream, cancellationToken,
                    maxBytes: null,
                    probeLength: Legacy.EarlyBiffWorkbook.ProbeLength,
                    probeLimit: Legacy.EarlyBiffWorkbook.ProbeInputLimitFor(options.LegacyXlsImportOptions.MaxInputBytes)).ConfigureAwait(false);
                if (ExcelDocumentLoadRouting.IsLegacyXls(sourceBytes, sourcePath)) {
                    LegacyXlsImportOptions importOptions = CreateConversionImportOptions(options.LegacyXlsImportOptions);
                    importOptions.CancellationToken = cancellationToken;
                    return LoadLegacyXlsFromNormalFlow(
                        sourceBytes,
                        readOnly: false,
                        saveOnDispose: false,
                        filePath: sourcePath,
                        importOptions: importOptions);
                }
            }

            return await LoadAsync(
                sourcePath,
                new ExcelLoadOptions {
                    PackageOptions = options.PackageOptions
                },
                cancellationToken).ConfigureAwait(false);
        }

        private static LegacyXlsImportOptions CreateConversionImportOptions(LegacyXlsImportOptions options) {
            return new LegacyXlsImportOptions {
                MaxInputBytes = options.MaxInputBytes,
                InputLimitName = options.InputLimitName,
                MaxDecodedImageBytes = options.MaxDecodedImageBytes,
                Password = options.Password,
                PreserveExternalWorkbookLinks = options.PreserveExternalWorkbookLinks,
                // Conversion loss policy depends on complete unsupported-content discovery.
                ReportUnsupportedContent = true
            };
        }

        private static List<OfficeConversionDiagnostic> CreateOfficeConversionDiagnostics(
            ExcelDocument document,
            string sourcePath,
            OfficeFormatDescriptor detectedFormat,
            OfficeFormatDescriptor destinationFormat,
            ExcelDocumentConversionOptions options,
            OfficeCompatibilityMode compatibilityMode,
            bool allowsLoss,
            out ExcelVisualFallbackPlan? visualFallback,
            out bool embedSourceCarrier) {
            var diagnostics = new List<OfficeConversionDiagnostic>();
            bool preserveLossySource = allowsLoss
                && (options.EmbedSourceWhenLossy || compatibilityMode == OfficeCompatibilityMode.PreservationOnly);
            OfficeFormatDescriptor declaredFormat = ExcelFormatCatalog.GetByExtension(sourcePath);
            if (!declaredFormat.Equals(detectedFormat)) {
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "excel-source-extension-mismatch",
                    OfficeConversionDiagnosticCategory.SourceFormat,
                    OfficeConversionDiagnosticSeverity.Warning,
                    $"The source extension declares {declaredFormat.Id}, but its package declares {detectedFormat.Id}. Package content was used.",
                    representsDataLoss: false));
            }

            if (document.EarlyBiffImportReport is LegacyImportReport early) {
                diagnostics.Add(new OfficeConversionDiagnostic(
                    early.SourceFormatId,
                    OfficeConversionDiagnosticCategory.SourceFormat,
                    OfficeConversionDiagnosticSeverity.Information,
                    "Imported a raw Excel worksheet or workbook using the " + early.SourceFormatId + " profile.",
                    representsDataLoss: false));
                foreach (OfficeCompatibilityFinding finding in early.Findings) {
                    diagnostics.Add(CreateExcelDataLossDiagnostic(
                        finding.Code,
                        finding.Message,
                        compatibilityMode,
                        preserveLossySource,
                        finding.Impact,
                        finding.SourceLocation));
                }
            }

            foreach (XlsUnsupportedFeature feature in document.LegacyXlsUnsupportedFeatures) {
                diagnostics.Add(CreateExcelDataLossDiagnostic(
                    feature.Code,
                    feature.Description,
                    compatibilityMode,
                    preserveLossySource,
                    GetLegacyXlsUnsupportedImpact(feature.Kind),
                    feature.SheetName));
            }
            foreach (XlsPreservedFeatureRecord feature in document.LegacyXlsPreservedFeatures) {
                diagnostics.Add(CreateExcelDataLossDiagnostic(
                    feature.Code,
                    feature.Description,
                    compatibilityMode,
                    preserveLossySource,
                    GetLegacyXlsUnsupportedImpact(feature.Kind),
                    feature.SheetName));
            }
            foreach (XlsUnsupportedSheet sheet in document.LegacyXlsUnsupportedSheets) {
                diagnostics.Add(CreateExcelDataLossDiagnostic(
                    $"Excel.LegacyXls.UnsupportedSheet.{sheet.Kind}",
                    $"Legacy sheet '{sheet.Name}' ({sheet.Kind}) was not projected as a normal worksheet.",
                    compatibilityMode,
                    preserveLossySource,
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Carrier
                        | OfficeCompatibilityImpacts.Editability,
                    sheet.Name));
            }
            foreach (XlsCompoundFeatureRecord feature in document.LegacyXlsCompoundFeatures.Where(IsLossyExcelCompoundFeature)) {
                diagnostics.Add(CreateExcelDataLossDiagnostic(
                    $"Excel.LegacyXls.Compound.{feature.Kind}",
                    $"Legacy compound feature '{feature.Kind}' with {feature.Entries.Count} entr{(feature.Entries.Count == 1 ? "y" : "ies")} is not projected into XLSX.",
                    compatibilityMode,
                    preserveLossySource,
                    GetLegacyXlsCompoundImpact(feature.Kind),
                    feature.Entries.FirstOrDefault()));
            }

            foreach (XlsbImportDiagnostic diagnostic in document.XlsbImportDiagnostics) {
                bool representsLoss = diagnostic.Severity != OfficeDiagnosticSeverity.Information;
                diagnostics.Add(new OfficeConversionDiagnostic(
                    diagnostic.Code,
                    representsLoss ? OfficeConversionDiagnosticCategory.DataLoss : OfficeConversionDiagnosticCategory.SourceFormat,
                    diagnostic.Severity == OfficeDiagnosticSeverity.Error
                        ? OfficeConversionDiagnosticSeverity.Error
                        : diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                            ? OfficeConversionDiagnosticSeverity.Warning
                            : OfficeConversionDiagnosticSeverity.Information,
                    diagnostic.Message,
                    representsLoss,
                    representsLoss
                        ? GetExcelGenericLossState(compatibilityMode, preserveLossySource)
                        : OfficeCompatibilityState.PreservedOpaque,
                    representsLoss
                        ? OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Editability
                        : OfficeCompatibilityImpacts.None,
                    CreateXlsbSourceLocation(diagnostic.PartName, diagnostic.RecordOffset)));
            }
            foreach (XlsbPreservedRecordInfo record in document.XlsbPreservedRecords.Where(static record => record.CarriesContent)) {
                diagnostics.Add(new OfficeConversionDiagnostic(
                    OfficeDiagnosticCodes.XlsbUnprojectedRecord,
                    OfficeConversionDiagnosticCategory.DataLoss,
                    OfficeConversionDiagnosticSeverity.Warning,
                    $"BIFF12 record 0x{record.RecordType:X} in '{record.PartName}' at offset {record.Offset} is retained in the XLSB source but is not projected into the editable workbook model or the converted target.",
                    representsDataLoss: true,
                    GetExcelGenericLossState(compatibilityMode, preserveLossySource),
                    OfficeCompatibilityImpacts.Semantic | OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Editability,
                    CreateXlsbSourceLocation(record.PartName, record.Offset)));
            }

            if (document.HasVbaProject && !destinationFormat.IsMacroEnabled) {
                OfficeCompatibilityState macroState = GetExcelGenericLossState(
                    compatibilityMode,
                    preserveLossySource);
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "excel-vba-project-removed",
                    OfficeConversionDiagnosticCategory.DataLoss,
                    macroState == OfficeCompatibilityState.Blocked
                        ? OfficeConversionDiagnosticSeverity.Error
                        : OfficeConversionDiagnosticSeverity.Warning,
                    $"The source contains VBA, but {destinationFormat.Extension} cannot carry a VBA project.",
                    representsDataLoss: true,
                    macroState,
                    OfficeCompatibilityImpacts.Behavioral | OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Security,
                    sourceLocation: "xl/vbaProject.bin"));
            }

            if (detectedFormat.Generation == OfficeFormatGeneration.Modern) {
                ExcelSignatureInfo signatures = document.InspectSignatures();
                if (signatures.HasSignatures) {
                    OfficeSignatureMutationPolicy signaturePolicy = options.SaveOptions?.SignatureMutationPolicy
                        ?? OfficeSignatureMutationPolicy.BlockSave;
                    bool signatureRewriteAllowed = signaturePolicy != OfficeSignatureMutationPolicy.BlockSave;
                    OfficeCompatibilityState signatureState = signatureRewriteAllowed
                        ? GetExcelGenericLossState(compatibilityMode, preserveLossySource)
                        : OfficeCompatibilityState.Blocked;
                    diagnostics.Add(new OfficeConversionDiagnostic(
                        "excel-digital-signature-invalidated",
                        OfficeConversionDiagnosticCategory.DataLoss,
                        signatureState == OfficeCompatibilityState.Blocked
                            ? OfficeConversionDiagnosticSeverity.Error
                            : OfficeConversionDiagnosticSeverity.Warning,
                        signatureRewriteAllowed
                            ? "Saving the converted package invalidates its existing digital signature. Signature markup is removed or retained according to the explicit save policy and must no longer be trusted."
                            : "The source carries digital-signature metadata and the configured save policy blocks conversion because rewriting the package can invalidate the signature.",
                        representsDataLoss: true,
                        signatureState,
                        OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier,
                        sourceLocation: "_xmlsignatures"));
                }
            }

            if (document._legacyXlsWasEncryptedSource
                && destinationFormat.Generation == OfficeFormatGeneration.Modern) {
                OfficeCompatibilityState encryptionState = GetExcelGenericLossState(
                    compatibilityMode,
                    preserveLossySource);
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "excel-password-encryption-removed",
                    OfficeConversionDiagnosticCategory.DataLoss,
                    encryptionState == OfficeCompatibilityState.Blocked
                        ? OfficeConversionDiagnosticSeverity.Error
                        : OfficeConversionDiagnosticSeverity.Warning,
                    "The legacy workbook was decrypted for import, but the requested modern destination is not password-encrypted. Save the converted artifact with an explicit encryption API if confidentiality must continue.",
                    representsDataLoss: true,
                    encryptionState,
                    OfficeCompatibilityImpacts.Security | OfficeCompatibilityImpacts.Carrier,
                    sourceLocation: "Workbook/FilePass"));
            }

            if (destinationFormat.Generation == OfficeFormatGeneration.Legacy
                && !string.Equals(destinationFormat.Extension, ".xls", StringComparison.Ordinal)) {
                diagnostics.Add(new OfficeConversionDiagnostic(
                    "excel-legacy-destination-not-writable",
                    OfficeConversionDiagnosticCategory.DestinationFormat,
                    OfficeConversionDiagnosticSeverity.Error,
                    $"{destinationFormat.Extension} is classified for import and reporting, but native output is currently limited to .xls among legacy Excel formats.",
                    representsDataLoss: false,
                    OfficeCompatibilityState.Blocked,
                    OfficeCompatibilityImpacts.None));
            }

            visualFallback = PlanExcelVisualFallback(
                document,
                destinationFormat,
                compatibilityMode,
                options,
                allowsLoss,
                diagnostics);
            bool hasBlockedFeature = diagnostics.Any(
                diagnostic => diagnostic.CompatibilityState == OfficeCompatibilityState.Blocked);
            embedSourceCarrier = visualFallback == null
                && preserveLossySource
                && !hasBlockedFeature
                && (compatibilityMode == OfficeCompatibilityMode.PreservationOnly
                    || diagnostics.Any(diagnostic => diagnostic.RepresentsDataLoss));
            if (embedSourceCarrier) {
                AddExcelSourceCarrierDiagnostic(
                    diagnostics,
                    embedded: true,
                    document.HasVbaProject,
                    visualFallback: false);
            }

            return diagnostics
                .GroupBy(diagnostic => string.Join("\0", diagnostic.Code, diagnostic.Message, diagnostic.SourceLocation), StringComparer.Ordinal)
                .Select(group => group.First())
                .ToList();
        }

        private static bool IsLossyExcelCompoundFeature(XlsCompoundFeatureRecord feature) {
            return feature.Kind == XlsCompoundFeatureRecordKind.VbaProject
                || feature.Kind == XlsCompoundFeatureRecordKind.OleObject
                || feature.Kind == XlsCompoundFeatureRecordKind.DigitalSignature;
        }

        private static string? CreateXlsbSourceLocation(string? partName, long? offset) {
            if (string.IsNullOrWhiteSpace(partName)) return offset.HasValue ? $"offset:{offset.Value}" : null;
            return offset.HasValue ? $"{partName}@{offset.Value}" : partName;
        }

        private static OfficeConversionDiagnostic CreateExcelDataLossDiagnostic(
            string code,
            string message,
            OfficeCompatibilityMode mode,
            bool embedSource,
            OfficeCompatibilityImpacts impact,
            string? sourceLocation = null) {
            OfficeCompatibilityState state = GetExcelGenericLossState(mode, embedSource);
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

        private static OfficeCompatibilityState GetExcelGenericLossState(
            OfficeCompatibilityMode mode,
            bool embedSource) => mode switch {
                OfficeCompatibilityMode.BestEffort => embedSource
                    ? OfficeCompatibilityState.EmbeddedSource
                    : OfficeCompatibilityState.Dropped,
                OfficeCompatibilityMode.PreservationOnly => OfficeCompatibilityState.EmbeddedSource,
                _ => OfficeCompatibilityState.Blocked
            };

        private static OfficeCompatibilityImpacts GetLegacyXlsUnsupportedImpact(
            XlsUnsupportedFeatureKind kind) {
            OfficeCompatibilityImpacts impact = OfficeCompatibilityImpacts.Semantic
                | OfficeCompatibilityImpacts.Carrier
                | OfficeCompatibilityImpacts.Editability;
            if (kind is XlsUnsupportedFeatureKind.VbaProject
                or XlsUnsupportedFeatureKind.OleObject
                or XlsUnsupportedFeatureKind.DrawingObject) {
                impact |= OfficeCompatibilityImpacts.Behavioral;
            }
            if (kind is XlsUnsupportedFeatureKind.VbaProject
                or XlsUnsupportedFeatureKind.OleObject
                or XlsUnsupportedFeatureKind.DigitalSignature
                or XlsUnsupportedFeatureKind.EncryptedWorkbook) {
                impact |= OfficeCompatibilityImpacts.Security;
            }
            return impact;
        }

        private static OfficeCompatibilityImpacts GetLegacyXlsCompoundImpact(
            XlsCompoundFeatureRecordKind kind) {
            OfficeCompatibilityImpacts impact = OfficeCompatibilityImpacts.Semantic
                | OfficeCompatibilityImpacts.Carrier
                | OfficeCompatibilityImpacts.Editability;
            if (kind is XlsCompoundFeatureRecordKind.VbaProject
                or XlsCompoundFeatureRecordKind.OleObject) {
                impact |= OfficeCompatibilityImpacts.Behavioral;
            }
            if (kind is XlsCompoundFeatureRecordKind.VbaProject
                or XlsCompoundFeatureRecordKind.OleObject
                or XlsCompoundFeatureRecordKind.DigitalSignature) {
                impact |= OfficeCompatibilityImpacts.Security;
            }
            return impact;
        }

        private static ExcelDocumentConversionResult CreateExcelConversionResult(
            OfficeFileConversion.Paths paths,
            ExcelFileFormat sourceFormat,
            ExcelFileFormat destinationFormat,
            OfficeFormatDescriptor sourceDescriptor,
            OfficeFormatDescriptor destinationDescriptor,
            IReadOnlyList<OfficeConversionDiagnostic> diagnostics,
            OfficeCompatibilityMode compatibilityMode,
            bool outputCreated,
            bool replacedExistingFile) {
            return new ExcelDocumentConversionResult(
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

        private static OfficeCompatibilityMode GetCompatibilityMode(ExcelDocumentConversionOptions options) {
            if (options.CompatibilityMode != OfficeCompatibilityMode.StrictNative) return options.CompatibilityMode;
            return options.LossPolicy == OfficeConversionLossPolicy.Allow
                ? OfficeCompatibilityMode.BestEffort
                : OfficeCompatibilityMode.StrictNative;
        }

        private static bool AllowsLoss(
            ExcelDocumentConversionOptions options,
            OfficeCompatibilityMode mode) => options.LossPolicy == OfficeConversionLossPolicy.Allow
            || mode == OfficeCompatibilityMode.PreferEditable
            || mode == OfficeCompatibilityMode.PreferVisual
            || mode == OfficeCompatibilityMode.BestEffort
            || mode == OfficeCompatibilityMode.PreservationOnly;

        private static ExcelFileFormat GetExcelFormat(string path) {
            OfficeFormatDescriptor descriptor = ExcelFormatCatalog.GetByExtension(path);
            if (descriptor.Encoding == OfficeFormatEncoding.CompoundBinary) return ExcelFileFormat.Xls;
            return descriptor.Encoding == OfficeFormatEncoding.BinaryOpenXml
                ? ExcelFileFormat.Xlsb
                : ExcelFileFormat.Xlsx;
        }
    }
}
