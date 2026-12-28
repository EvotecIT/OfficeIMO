using OfficeIMO.Epub;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private PreparedRequest PrepareRequest(OfficeWorkflowRequest request) {
        string id = request.Id;
        OfficeWorkflowOperation operation = request.Operation;
        try {
            ValidatedRequest validated = ValidateRequest(request);
            return new PreparedRequest(validated.Id, validated.Operation, validated, null);
        } catch (Exception exception) when (exception is not OutOfMemoryException and not StackOverflowException) {
            return new PreparedRequest(id, operation, null, exception);
        }
    }

    private ValidatedRequest ValidateRequest(OfficeWorkflowRequest request) {
        if ((request.Id == null || string.IsNullOrWhiteSpace(request.Id))) throw new ArgumentException("Request id cannot be empty.", nameof(request));
        if (!Enum.IsDefined(typeof(OfficeWorkflowOperation), request.Operation)) {
            throw new ArgumentOutOfRangeException(nameof(request), request.Operation, "Choose a supported workflow operation.");
        }
        if (!Enum.IsDefined(typeof(OfficeFileConflictPolicy), request.FileConflict)) {
            throw new ArgumentOutOfRangeException(nameof(request), request.FileConflict, "Choose a supported output conflict policy.");
        }
        if (!Enum.IsDefined(typeof(OfficeConversionProfile), request.OutputProfile)) {
            throw new ArgumentOutOfRangeException(nameof(request), request.OutputProfile, "Choose a supported workflow output profile.");
        }
        if ((request.InputPath == null || string.IsNullOrWhiteSpace(request.InputPath))) throw new ArgumentException("Input path cannot be empty.", nameof(request));
        _conversions.TryGetValue(request.Operation == OfficeWorkflowOperation.Convert ? request.ConversionRouteId ?? string.Empty : string.Empty,
            out OfficeWorkflowConversionRegistration? registration);
        if (_registeredConversionsOnly && registration is null)
            throw new ArgumentException("This runner runs only its registered conversions; choose one of its conversion routes.", nameof(request));
        var providerPackage = request.InputDirectoryPackage;
        if (providerPackage is not null && (request.InputStream is not null || registration?.DirectoryPackageInput is null))
            throw new ArgumentException("A provider directory package requires a registered package conversion and cannot also specify a stream.", nameof(request));
        bool localDirectoryPackage = providerPackage is null && request.InputStream is null && registration?.DirectoryPackageInput is not null &&
            OfficeStorageIdentity.GetLocalPath(request.InputPath) is { } local && Directory.Exists(local);
        string inputPath = providerPackage is not null ? OfficeStorageIdentity.Normalize(request.InputPath)
            : ValidateInputLocation(request.InputPath, request.InputStream, localDirectoryPackage);
        string inputName = providerPackage?.Name ?? request.InputStream?.Name ?? inputPath;
        OfficeOperationLimits limits = (request.Limits ?? throw new ArgumentException("Workflow limits cannot be null.", nameof(request))).CloneAndValidate();
        OfficeWorkflowRoute? route = null;
        string? comparisonPath = null;
        string? outputPath = (request.OutputPath == null || string.IsNullOrWhiteSpace(request.OutputPath)) ? null
            : request.OutputStream is null ? ValidateLocalOutput(request.OutputPath) : OfficeStorageIdentity.Normalize(request.OutputPath);
        string? outputName = request.OutputStream?.Name ?? outputPath;
        if (request.OutputStream is not null && (outputPath is null || request.FileConflict != OfficeFileConflictPolicy.Replace)) {
            throw new ArgumentException("A provider output requires an explicit destination and the Replace policy after direct-write confirmation.", nameof(request));
        }

        if ((request.InputStream is not null || providerPackage is not null) && outputPath is null &&
            request.Operation is not (OfficeWorkflowOperation.Inspect or OfficeWorkflowOperation.RepairPlan or OfficeWorkflowOperation.Compare or OfficeWorkflowOperation.AnalyzeWordImages)) {
            throw new ArgumentException("A provider input requires an explicit output destination.", nameof(request));
        }
        if (request.Operation != OfficeWorkflowOperation.Compare &&
            (request.ComparisonExpectedPages is not null || request.ComparisonActualPages is not null))
            throw new ArgumentException("Comparison page scopes require a comparison operation.", nameof(request));
        if (request.ComparisonStream is not null && request.Operation != OfficeWorkflowOperation.Compare) {
            throw new ArgumentException("A comparison provider is valid only for a comparison operation.", nameof(request));
        }

        if (request.Operation == OfficeWorkflowOperation.Convert) {
            route = ConversionRoutes.FirstOrDefault(item => string.Equals(item.Id, request.ConversionRouteId, StringComparison.OrdinalIgnoreCase))
                ?? throw new ArgumentException("Choose a supported conversion route.", nameof(request));
            string extension = OfficeConversionCapabilityCatalog.GetSourceExtension(inputName);
            if (!route.SourceExtensions.Any(item => string.Equals(NormalizeExtension(item), extension, StringComparison.OrdinalIgnoreCase))) {
                throw new ArgumentException($"Route '{route.Id}' does not accept '{extension}' input.", nameof(request));
            }
            string targetExtension = NormalizeExtension(route.TargetExtension);
            request.ConversionOptions?.EpubSave?.Validate();
            EpubReaderProfile readerProfile = request.ConversionOptions?.EpubSave?.ReaderProfile ?? EpubReaderProfile.Standard;
            if (readerProfile != EpubReaderProfile.Standard && targetExtension != ".epub")
                throw new ArgumentException("EPUB reader profiles require EPUB output.", nameof(request));
            outputPath ??= Path.ChangeExtension(inputPath,
                readerProfile == EpubReaderProfile.Kobo ? EpubSaveOptions.KoboExtension : targetExtension);
            EpubSaveOptions.ValidateReaderOutputPath(outputName ?? outputPath, readerProfile);
            if (!string.Equals(Path.GetExtension(outputName ?? outputPath), NormalizeExtension(route.TargetExtension), StringComparison.OrdinalIgnoreCase)) {
                throw new ArgumentException($"Route '{route.Id}' requires a '{NormalizeExtension(route.TargetExtension)}' output.", nameof(request));
            }
            if (!route.SupportedOutputProfiles.Contains(request.OutputProfile)) {
                throw new ArgumentException(
                    $"The {route.Id} route currently supports only the Faithful output profile.",
                    nameof(request));
            }
        } else if (request.Operation is OfficeWorkflowOperation.AnalyzeWordImages or OfficeWorkflowOperation.OptimizeWordImages) {
            string extension = Path.GetExtension(inputName).ToLowerInvariant();
            if (extension is not (".docx" or ".doc"))
                throw new ArgumentException("Word image optimization accepts DOCX or supported legacy DOC input.", nameof(request));
            if (request.OutputProfile != OfficeConversionProfile.Faithful)
                throw new ArgumentException("Word image optimization uses explicit image settings with the Faithful output profile.", nameof(request));
            if (request.Operation == OfficeWorkflowOperation.AnalyzeWordImages) {
                if (outputPath != null) throw new ArgumentException("Image analysis does not publish an artifact.", nameof(request));
            } else {
                outputPath ??= Path.Combine(Path.GetDirectoryName(inputPath)!, Path.GetFileNameWithoutExtension(inputPath) + ".optimized" + extension);
                string outputExtension = Path.GetExtension(outputName ?? outputPath).ToLowerInvariant();
                if (outputExtension is not (".docx" or ".doc" or ".pdf"))
                    throw new ArgumentException("Choose a DOCX, supported legacy DOC, or PDF output.", nameof(request));
            }
        } else if (request.Operation == OfficeWorkflowOperation.Compare) {
            if ((request.ComparisonPath == null || string.IsNullOrWhiteSpace(request.ComparisonPath))) throw new ArgumentException("PDF comparison requires a second input path.", nameof(request));
            comparisonPath = ValidateInputLocation(request.ComparisonPath, request.ComparisonStream);
            EnsurePdfExtension(inputName);
            EnsurePdfExtension(request.ComparisonStream?.Name ?? comparisonPath);
            if (outputPath is not null && !string.Equals(Path.GetExtension(outputName ?? outputPath), ".html", StringComparison.OrdinalIgnoreCase)) {
                throw new ArgumentException("Comparison output must be an HTML gallery.", nameof(request));
            }
        } else {
            EnsurePdfExtension(inputName);
            if (request.Operation == OfficeWorkflowOperation.Optimize &&
                request.OutputProfile == OfficeConversionProfile.TextOnly) {
                throw new ArgumentException(
                    "Lossless PDF optimization does not support the TextOnly output profile.",
                    nameof(request));
            }
            if (request.Operation is OfficeWorkflowOperation.Optimize or OfficeWorkflowOperation.Repair or OfficeWorkflowOperation.Sanitize or OfficeWorkflowOperation.ExtractPages or OfficeWorkflowOperation.ProtectPdf or OfficeWorkflowOperation.RemovePdfProtection or OfficeWorkflowOperation.SignPdf or OfficeWorkflowOperation.ScanCleanup or OfficeWorkflowOperation.ConvertToPdfA || IsPageEdit(request.Operation)) {
                outputPath ??= Path.Combine(
                    Path.GetDirectoryName(inputPath)!,
                    Path.GetFileNameWithoutExtension(inputPath) + "." + request.Operation.ToString().ToLowerInvariant() + ".pdf");
                EnsurePdfExtension(outputName ?? outputPath);
            } else if (request.Operation is OfficeWorkflowOperation.Inspect or OfficeWorkflowOperation.RepairPlan && outputPath is not null) {
                throw new ArgumentException("The selected report-only operation does not publish an artifact.", nameof(request));
            }
        }

        if (request.ConversionOptions is not null && route is null)
            throw new ArgumentException("Conversion settings are valid only for conversion operations.", nameof(request));

        if (request.RouteOptions is not null && registration is null)
            throw new ArgumentException("Adapter conversion settings require a registered conversion route.", nameof(request));
        IOfficeConversionRouteOptions? registeredSettings = registration?.SnapshotSettings(request.RouteOptions);
        OfficeConversionOptions? unifiedOptions = request.ConversionOptions?.Clone();
        if (unifiedOptions?.Culture is { } culture) {
            OfficeConverter.ValidateCultureRoute(culture, route!.Id, request.OutputProfile);
            if (registration?.WithCulture is { } withCulture) registeredSettings = withCulture(registeredSettings, culture);
        }
        OfficeWorkflowRenderingOptions? conversionOptions = unifiedOptions == null ? null
            : OfficeWorkflowRenderingOptions.Capture(unifiedOptions).ForRoute(route!).Snapshot(route!);
        bool wordImages = request.Operation is OfficeWorkflowOperation.AnalyzeWordImages or OfficeWorkflowOperation.OptimizeWordImages;
        if (!wordImages && request.WordImageOptimization != null)
            throw new ArgumentException("Word image settings are valid only for Word image operations.", nameof(request));
        var wordImageOptimization = wordImages ? (request.WordImageOptimization ?? new OfficeIMO.Word.WordImageOptimizationOptions()).Clone() : null;
        OfficeScanCleanupOptions? scanCleanup = request.ScanCleanup?.Snapshot();
        if ((request.Operation == OfficeWorkflowOperation.ScanCleanup) != (scanCleanup != null))
            throw new ArgumentException("ScanCleanup requires scan settings; other operations cannot accept them.", nameof(request));
        if (scanCleanup != null && request.OutputProfile != OfficeConversionProfile.Faithful)
            throw new ArgumentException("Scan preparation does not support conversion output profiles.", nameof(request));

        ValidatePageEdit(request);
        if (request.Operation == OfficeWorkflowOperation.ExtractPages) {
            if (request.MaxExtractedPages is < 1 or > 100000)
                throw new ArgumentOutOfRangeException(nameof(request.MaxExtractedPages));
            if (request.PageSelector is null)
                throw new ArgumentException("Page extraction requires a page selector.", nameof(request));
            if (request.OutputProfile != OfficeConversionProfile.Faithful)
                throw new ArgumentException("Page extraction supports only the Faithful output profile.", nameof(request));
        } else if (request.PageSelector is not null && !IsPageEdit(request.Operation)) {
            throw new ArgumentException("A page selector is valid only for page extraction and page numbers.", nameof(request));
        }

        var encryption = request.OutputEncryption?.Clone();
        bool signing = request.Operation == OfficeWorkflowOperation.SignPdf;
        var signatureOptions = SnapshotSignatureOptions(request.OutputSignatureOptions);
        if (signing) {
            if (request.OutputSigner is null || request.OutputSignatureValidator is null || signatureOptions is null)
                throw new ArgumentException("Signing requires a signer, signature settings, and a cryptographic verifier.", nameof(request));
            if (request.OutputProfile != OfficeConversionProfile.Faithful)
                throw new ArgumentException("Signing supports only the Faithful output profile.", nameof(request));
        } else if (request.OutputSigner is not null || signatureOptions is not null || request.OutputSignatureValidator is not null)
            throw new ArgumentException("Signature settings are valid only for SignPdf.", nameof(request));
        bool pdfA = request.Operation == OfficeWorkflowOperation.ConvertToPdfA;
        if (!pdfA && request.PdfAConversion is not null)
            throw new ArgumentException("PDF/A conversion settings are valid only for ConvertToPdfA.", nameof(request));
        OfficeIMO.Pdf.PdfAExportOptions? pdfAConversion = SnapshotPdfAConversion(request.PdfAConversion);
        if (pdfA) {
            if (request.OutputProfile != OfficeConversionProfile.Faithful)
                throw new ArgumentException("PDF/A conversion supports only the Faithful output profile.", nameof(request));
            if (pdfAConversion is not null && (!IsPdfAProfile(pdfAConversion.Profile) || !Enum.IsDefined(typeof(OfficeIMO.Pdf.PdfAAttachmentPolicy), pdfAConversion.Attachments)))
                throw new ArgumentException("Choose a PDF/A-1b, 2b, 2u, 3b, 3u, 4 or 4f profile and a defined attachment policy.", nameof(request));
        }
        if (request.PdfOptimization is not null) {
            if (request.Operation != OfficeWorkflowOperation.Optimize)
                throw new ArgumentException("PDF optimization settings are valid only for Optimize.", nameof(request));
            if (request.OutputProfile != OfficeConversionProfile.Faithful)
                throw new ArgumentException("Choose either PDF optimization settings or an output profile.", nameof(request));
        }
        bool securityOutput = request.Operation is OfficeWorkflowOperation.ProtectPdf or OfficeWorkflowOperation.RemovePdfProtection;
        if (request.Operation == OfficeWorkflowOperation.ProtectPdf) {
            if (encryption is null || !OfficeRuntimeCompatibility.IsDefined(encryption.Algorithm))
                throw new ArgumentException("Choose valid PDF output encryption settings.", nameof(request));
        } else if (encryption is not null) throw new ArgumentException("Output encryption is valid only for ProtectPdf.", nameof(request));
        if (!securityOutput && request.PdfOwnerPassword is not null)
            throw new ArgumentException("The owner password is valid only for protection workflows.", nameof(request));
        if (securityOutput && request.OutputProfile != OfficeConversionProfile.Faithful)
            throw new ArgumentException("Protection workflows support only the Faithful output profile.", nameof(request));
        var conversionEncryption = request.Operation == OfficeWorkflowOperation.Convert && route?.TargetExtension == ".pdf"
            ? conversionOptions?.GetOutputPdfOptions()?.Encryption : null;
        if (request.InputPdfLoadOptions is not null &&
            (request.Operation != OfficeWorkflowOperation.Convert || route?.SourceExtensions.Contains(".pdf", StringComparer.OrdinalIgnoreCase) != true))
            throw new ArgumentException("Primary PDF read settings require a PDF conversion input.", nameof(request));
        OfficeIMO.Pdf.PdfLoadOptions inputPdfLoadOptions = request.InputPdfLoadOptions?.Snapshot(null, null, includeInput: true)
            ?? CreatePdfLoadOptions(securityOutput ? request.PdfOwnerPassword ?? request.PdfPassword : request.PdfPassword, limits.MaxInputBytes);
        if (request.InputPdfLoadOptions is not null && request.PdfPassword is not null)
            throw new ArgumentException("Specify the PDF password in either the primary read settings or PdfPassword.", nameof(request));
        // PDF/A forbids encryption, so the converted copy reopens without the source password.
        string? outputPassword = pdfA ? null : securityOutput ? encryption?.OwnerPassword ?? encryption?.UserPassword
            : conversionEncryption?.OwnerPassword ?? conversionEncryption?.UserPassword ?? request.PdfPassword;
        var outputOptions = CreatePdfLoadOptions(outputPassword, limits.MaxOutputBytes);
        var outputEncryption = encryption ?? conversionEncryption;
        if (outputEncryption?.AesCryptographyProvider is not null) outputOptions = OfficeIMO.Pdf.PdfLoadOptions.WithAesCryptographyProvider(outputOptions, outputEncryption.AesCryptographyProvider);
        if (localDirectoryPackage && OfficeStorageIdentity.GetLocalPath(outputPath ?? string.Empty) is { } localOutput &&
            OfficePathIdentity.IsSameOrDescendant(localOutput, inputPath))
            throw new ArgumentException("A conversion output cannot be placed inside its source directory package.", nameof(request));
        Func<string, FileStream>? openLocal = request.InputStream is null && providerPackage is null && !localDirectoryPackage ? request.OpenLocalInput : null;
        OfficeWorkflowStreamInput? inputStream = localDirectoryPackage
            ? registration!.DirectoryPackageInput!(inputPath, limits.CloneAndValidate(), registeredSettings)
            : request.InputStream;
        if (localDirectoryPackage && (inputStream is null || inputStream.SnapshotKind != OfficeWorkflowSourceSnapshotKind.DirectoryPackage || inputStream.SourcePublicationGuard is null))
            throw new ArgumentException("A directory-package owner must provide a directory snapshot input and package output-separation guard.");
        if ((request.Operation is OfficeWorkflowOperation.ExtractPages or OfficeWorkflowOperation.ScanCleanup || securityOutput || pdfA || signing || IsPageEdit(request.Operation) || registration is not null || wordImages) && inputStream is null && providerPackage is null) {
            inputStream = new OfficeWorkflowStreamInput(Path.GetFileName(inputPath), token => {
                token.ThrowIfCancellationRequested();
                return Task.FromResult<Stream>((openLocal ?? OfficeWorkflowInputReader.OpenLocalRead)(inputPath));
            });
        }

        return new ValidatedRequest(
            request.Id,
            request.Operation,
            inputPath,
            comparisonPath,
            outputPath,
            route,
            request.FileConflict,
            request.OutputProfile,
            limits,
            inputPdfLoadOptions,
            CreatePdfLoadOptions(request.ComparisonPdfPassword ?? request.PdfPassword, limits.MaxInputBytes),
            outputOptions,
            request.PublicationGuard,
            inputStream, request.ComparisonStream, request.OutputStream, encryption, request.PdfOwnerPassword ?? request.PdfPassword,
            request.OutputSigner, signatureOptions, request.OutputSignatureValidator, conversionOptions, scanCleanup, registration, registeredSettings, wordImageOptimization, providerPackage,
            request.PageSelector, request.MaxExtractedPages, request.ComparisonExpectedPages, request.ComparisonActualPages, unifiedOptions,
            pdfAConversion, request.PageNumbers?.Clone(), request.Watermark?.Clone(), request.PageCrop,
            request.PdfOptimization?.Clone(), inputStream is null ? openLocal : null);
    }

    private static bool IsPdfAProfile(OfficeIMO.Pdf.PdfComplianceProfile profile) => profile is OfficeIMO.Pdf.PdfComplianceProfile.PdfA1B or OfficeIMO.Pdf.PdfComplianceProfile.PdfA2B or
        OfficeIMO.Pdf.PdfComplianceProfile.PdfA2U or OfficeIMO.Pdf.PdfComplianceProfile.PdfA3B or OfficeIMO.Pdf.PdfComplianceProfile.PdfA3U or
        OfficeIMO.Pdf.PdfComplianceProfile.PdfA4 or OfficeIMO.Pdf.PdfComplianceProfile.PdfA4F;

    private static string ValidateInputLocation(string location, OfficeWorkflowStreamInput? stream, bool directoryPackage = false) {
        if (stream is not null) return OfficeStorageIdentity.Normalize(location);
        string path = OfficeStorageIdentity.GetLocalPath(location)
            ?? throw new ArgumentException("A provider input requires a stream access contract.", nameof(location));
        if (!(directoryPackage ? Directory.Exists(path) : File.Exists(path))) throw new FileNotFoundException("The workflow input file does not exist.", path);
        return directoryPackage ? OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(path) : path;
    }

    private static string ValidateLocalOutput(string location) => OfficeStorageIdentity.GetLocalPath(location)
        ?? throw new NotSupportedException("This workflow requires a filesystem output destination. Choose a local destination.");

    private static void ReportInputStagingCleanupFailure(Exception error, List<OfficeDiagnostic> diagnostics) {
        if (error.Data[OfficeStreamFileSnapshot.CleanupFailureDataKey] is string directory) {
            diagnostics.Add(WorkflowDiagnostics.Create("InputStagingCleanupFailed",
                "Private input staging could not be removed: " + directory,
                OfficeDiagnosticSeverity.Warning, "cleanup"));
        }
    }

    private sealed partial class WorkflowInputSnapshots : IDisposable {
        private readonly List<(OfficeStreamFileSnapshot Snapshot, OfficeWorkflowStreamInput Source, WorkflowSourceAccess Access)> _snapshots = new();

        internal async Task<ValidatedImageExportRequest> CaptureAsync(ValidatedImageExportRequest request, CancellationToken token) {
            string inputPath = await CaptureOneAsync(request.InputPath, request.InputStream, request.Limits.MaxInputBytes, token).ConfigureAwait(false);
            return request with { InputPath = inputPath, PublicationGuard = Guard(request.PublicationGuard, request.Limits.MaxInputBytes, [request.InputPath]) };
        }

        internal async Task<ValidatedRequest> CaptureAsync(ValidatedRequest request, CancellationToken token) {
            if (request.InputDirectoryPackage is not null) return await CapturePackageAsync(request, token).ConfigureAwait(false);
            string inputPath = await CaptureOneAsync(request.InputPath, request.InputStream, request.Limits.MaxInputBytes, token).ConfigureAwait(false);
            string? comparisonPath = request.ComparisonPath is null ? null
                : await CaptureOneAsync(request.ComparisonPath, request.ComparisonStream, request.Limits.MaxInputBytes, token).ConfigureAwait(false);
            string[] protectedSources = new[] { request.InputPath, request.ComparisonPath }.OfType<string>().ToArray();
            return request with {
                InputPath = inputPath,
                ComparisonPath = comparisonPath,
                PublicationGuard = Guard(request.PublicationGuard, request.Limits.MaxInputBytes, protectedSources, request.OutputStream)
            };
        }

        internal async Task<ValidatedAssemblyRequest> CaptureAsync(ValidatedAssemblyRequest request, CancellationToken token) {
            var sources = new List<string>(request.Sources.Count);
            var stagedStreams = new Dictionary<string, OfficeWorkflowStreamInput>(StringComparer.Ordinal);
            var sourceLocations = new Dictionary<string, string>(StringComparer.Ordinal);
            long remainingBytes = request.Limits.MaxInputBytes;
            int remainingEntries = request.Options.MaxDiscoveredEntries;
            foreach (string location in request.Sources) {
                if (request.SourceDirectories?.TryGetValue(location, out OfficeWorkflowDirectoryInput? directory) == true) {
                    var captured = await CaptureDirectoryAsync(directory, request.Options.IncludeSubdirectories,
                        remainingEntries, remainingBytes, token).ConfigureAwait(false);
                    remainingBytes -= captured.Bytes;
                    remainingEntries -= captured.Entries;
                    sources.Add(captured.Path);
                    sourceLocations[captured.Path] = location;
                    continue;
                }
                request.SourceStreams.TryGetValue(location, out OfficeWorkflowStreamInput? source);
                if (source is not null && remainingBytes <= 0) throw new OfficeLimitExceededException("workflow", "MaxInputBytes", null, message: "The provider inputs exceed the workflow input limit.");
                string path = await CaptureOneAsync(location, source, remainingBytes, token).ConfigureAwait(false);
                if (source is not null) {
                    remainingBytes -= _snapshots[_snapshots.Count - 1].Snapshot.Length;
                    stagedStreams[path] = source;
                    sourceLocations[path] = location;
                }
                sources.Add(path);
            }
            return request with {
                Sources = sources,
                SourceStreams = stagedStreams,
                SourceLocations = sourceLocations,
                PublicationGuard = Guard(request.PublicationGuard, request.Limits.MaxInputBytes,
                    request.Sources.Where(source => request.SourceDirectories?.ContainsKey(source) != true)
                        .Concat(_directoryFiles.Select(item => item.Access.Location)).ToArray(), request.OutputStream)
            };
        }

        internal IOfficePublicationGuard? Guard(IOfficePublicationGuard? host, long maximumBytes,
            string[]? protectedSources = null, OfficeWorkflowStreamOutput? output = null) {
            if (_directoryManifests.Count > 0) host = new DirectoryMembershipPublicationGuard(host, _directoryManifests.ToArray());
            if (protectedSources is not null) host = new WorkflowScopedSourcePublicationGuard(host, protectedSources,
                _snapshots.Select(item => item.Access).Concat(_directoryFiles.Select(item => item.Access)).ToArray(), output);
            var fingerprints = _snapshots.Select(item => (item.Source, item.Snapshot.Fingerprint))
                .Concat(_directoryFiles.Select(item => (item.Source, item.Fingerprint))).ToArray();
            return fingerprints.Length == 0 ? host : new VerifiedProviderPublicationGuard(host, fingerprints, maximumBytes);
        }

        internal void ReportSourceCapture(List<OfficeDiagnostic> diagnostics) {
            foreach (var item in _snapshots.Select(item => (item.Snapshot, item.Source)).Concat(_packageSnapshots)) {
                diagnostics.Add(WorkflowDiagnostics.Create("SourceSnapshot", "Conversion used one bounded source snapshot. Source identity checks are required before publication.",
                    stage: "validate", details: new Dictionary<string, string>(StringComparer.Ordinal) {
                        ["sourceName"] = item.Source.Name,
                        ["snapshotKind"] = item.Source.SnapshotKind.ToString(),
                        ["sha256"] = item.Snapshot.Fingerprint,
                        ["bytes"] = item.Snapshot.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    }));
            }
        }

        internal async Task<string> CaptureOneAsync(string location, OfficeWorkflowStreamInput? source, long maximumBytes, CancellationToken token) {
            if (source is null) return location;
            var access = new WorkflowSourceAccess(location, source);
            source = access.CreateInput();
            var snapshot = await OfficeStreamFileSnapshot.CaptureAsync(source.OpenRead, Path.GetExtension(source.Name),
                maximumBytes, source.ExpectedSha256, token).ConfigureAwait(false);
            _snapshots.Add((snapshot, source, access));
            return snapshot.FilePath;
        }

        internal async Task VerifyAsync(long maximumBytes, CancellationToken token) {
            foreach (var item in _snapshots) await item.Snapshot.VerifySourceAsync(item.Source.OpenRead, maximumBytes, token).ConfigureAwait(false);
        }

        internal void Cleanup(List<OfficeDiagnostic> diagnostics) {
            try { Dispose(); } catch (IOException error) {
                diagnostics.Add(WorkflowDiagnostics.Create("InputStagingCleanupFailed", error.Message,
                    OfficeDiagnosticSeverity.Warning, "cleanup"));
            }
        }

        public void Dispose() {
            List<Exception>? failures = null;
            CleanupDirectories(ref failures);
            foreach (var snapshot in _snapshots.Select(item => item.Snapshot).Concat(_packageSnapshots.Select(item => item.Snapshot))) {
                try { snapshot.Dispose(); } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                    (failures ??= new()).Add(error);
                }
            }
            if (failures is not null) throw new IOException("Private workflow inputs could not be removed.", new AggregateException(failures));
            _snapshots.Clear();
            _packageSnapshots.Clear();
        }
    }

    private sealed class VerifiedProviderPublicationGuard(IOfficePublicationGuard? host,
        (OfficeWorkflowStreamInput Source, string Fingerprint)[] inputs, long maximumBytes) : IOfficePublicationGuard {
        public async Task<bool> CanPublishAsync(string path, bool isDirectory, CancellationToken token) {
            if (host is not null && !await host.CanPublishAsync(path, isDirectory, token).ConfigureAwait(false)) return false;
            foreach (var input in inputs) {
                await OfficeStreamPublication.VerifyFingerprintAsync(input.Source.OpenRead, input.Fingerprint, maximumBytes, token).ConfigureAwait(false);
            }
            return true;
        }
    }

}
