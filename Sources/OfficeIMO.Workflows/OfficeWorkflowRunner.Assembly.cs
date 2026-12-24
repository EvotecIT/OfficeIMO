using System.Diagnostics;
using System.Security.Cryptography;
using OfficeIMO.Archives;
using OfficeIMO.Archives.RarLegacy;
using OfficeIMO.Core.Internal;
using OfficeIMO.Html;
using OfficeIMO.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private const int AssemblyInputBufferSize = 81920;
    private static bool IsAssemblyArchive(string path) =>
        PdfAssemblyOptions.ArchiveSuffixes.Any(suffix => path.EndsWith(suffix, StringComparison.OrdinalIgnoreCase));

    private static readonly HashSet<string> AssemblyImageExtensions = new(StringComparer.OrdinalIgnoreCase) {
        ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".ico", ".pcx", ".heic", ".heif", ".hif"
    };
    private static readonly IReadOnlyDictionary<string, string> AssemblyOfficeRoutes =
        new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) {
            [".docx"] = "docx-pdf",
            [".xlsx"] = "xlsx-pdf",
            [".pptx"] = "pptx-pdf",
            [".xps"] = "xps-pdf",
            [".chm"] = "chm-pdf",
            [".djvu"] = "djvu-pdf",
            [".djv"] = "djvu-pdf",
            [".oxps"] = "xps-pdf",
            [".html"] = "html-pdf",
            [".htm"] = "html-pdf"
        };

    /// <inheritdoc />
    public async Task<PdfAssemblyResult> AssemblePdfAsync(
        PdfAssemblyRequest request,
        IProgress<OfficeWorkflowProgress>? progress = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        var stopwatch = Stopwatch.StartNew();
        var diagnostics = new List<OfficeDiagnostic>();
        string? stagingPath = null;
        string? providerStagingDirectory = null;
        string? extractionRoot = null;
        int sourceCount = 0;
        int pageCount = 0;
        long inputBytes = 0L;
        long normalizedBytes = 0L;
        WorkflowFailureStage failureStage = WorkflowFailureStage.Validation;
        ValidatedAssemblyRequest? validated = null;
        var inputs = new WorkflowInputSnapshots();
        var stagingGuard = request.PublicationGuard as IOfficeStagingGuard;

        try {
            validated = ValidateAssemblyRequest(request);
            failureStage = WorkflowFailureStage.Input;
            Report(progress, validated.Id, "discover", "Discovering supported input documents", 0.04D);
            cancellationToken.ThrowIfCancellationRequested();

            validated = await inputs.CaptureAsync(validated, cancellationToken).ConfigureAwait(false);

            extractionRoot = OfficeTemporaryDirectory.Create("officeimo-assembly-");
            IReadOnlyList<AssemblySource> sources = ExpandAssemblySources(
                validated,
                extractionRoot,
                diagnostics,
                out inputBytes,
                cancellationToken);
            OfficeWorkflowRoute? unsupportedProfile = sources.Select(static source => source.Route)
                .FirstOrDefault(route => route != null && !route.SupportedOutputProfiles.Contains(validated.OutputProfile));
            if (unsupportedProfile != null) {
                throw new ArgumentException(
                    "Assembly route '" + unsupportedProfile.Id + "' supports only these output profiles: " +
                    string.Join(", ", unsupportedProfile.SupportedOutputProfiles) + ".",
                    nameof(request));
            }
            sourceCount = sources.Count;
            var documents = new List<PdfDocument>(sources.Count);
            for (int index = 0; index < sources.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                AssemblySource source = sources[index];
                double fraction = 0.12D + (double)index / Math.Max(1, sources.Count) * 0.55D;
                Report(progress, validated.Id, "normalize", $"Preparing {index + 1:N0} of {sources.Count:N0} inputs", fraction);
                long remainingOutputBytes = validated.Limits.MaxOutputBytes - normalizedBytes;
                if (remainingOutputBytes <= 0L) {
                    throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create(
                        $"Normalized inputs exceed the configured {validated.Limits.MaxOutputBytes:N0}-byte output limit.");
                }
                PdfDocument normalized = NormalizeAssemblySource(
                    source,
                    validated,
                    remainingOutputBytes,
                    sources.Count > 1,
                    diagnostics,
                    cancellationToken);
                using (var measurement = new OfficeWorkflowBoundedCountingStream(remainingOutputBytes)) {
                    await normalized.SaveAsync(measurement, new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }, cancellationToken).ConfigureAwait(false);
                    normalizedBytes = checked(normalizedBytes + measurement.Length);
                }
                documents.Add(normalized);
            }

            Report(progress, validated.Id, "merge", "Combining normalized PDF pages", 0.7D);
            failureStage = WorkflowFailureStage.Operation;
            cancellationToken.ThrowIfCancellationRequested();
            PdfDocument merged = documents.Count == 1 ? documents[0] : PdfDocument.Merge(documents, cancellationToken);

            string outputDirectory = validated.OutputStream is null ? Path.GetDirectoryName(validated.OutputPath)!
                : providerStagingDirectory = OfficeTemporaryDirectory.Create("officeimo-provider-output-");
            failureStage = WorkflowFailureStage.Output;
            if (validated.OutputStream is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(outputDirectory, cancellationToken).ConfigureAwait(false);
            Directory.CreateDirectory(outputDirectory);
            if (validated.OutputStream is null && stagingGuard is not null)
                await stagingGuard.EnsureStagingDirectoryAllowedAsync(outputDirectory, cancellationToken).ConfigureAwait(false);
            stagingPath = Path.Combine(outputDirectory, ".officeimo-" + Guid.NewGuid().ToString("N") + ".tmp");
            using (var outputStream = new FileStream(
                stagingPath,
                FileMode.CreateNew,
                FileAccess.Write,
                FileShare.None,
                81920,
                FileOptions.Asynchronous | FileOptions.SequentialScan))
            using (var boundedOutput = new OfficeWorkflowBoundedWriteStream(
                outputStream,
                validated.Limits.MaxOutputBytes,
                leaveOpen: false)) {
                await merged.SaveAsync(boundedOutput, new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }, cancellationToken).ConfigureAwait(false);
            }
            cancellationToken.ThrowIfCancellationRequested();
            long stagedOutputBytes = new FileInfo(stagingPath).Length;

            Report(progress, validated.Id, "validate-output", "Reopening the assembled PDF", 0.84D);
            PdfDocument reopened = await PdfDocument
                .LoadAsync(stagingPath, validated.OutputPdfLoadOptions, cancellationToken)
                .ConfigureAwait(false);
            PdfDocumentInfo info = reopened.Inspect(validated.OutputPdfLoadOptions, cancellationToken);
            pageCount = info.PageCount;
            if (pageCount < 1) throw new InvalidOperationException("The assembled PDF has no pages.");
            diagnostics.Add(WorkflowDiagnostics.Create(
                "AssemblyReopened",
                "The staged PDF was reopened through OfficeIMO.Pdf before publication.",
                stage: "validate-output",
                details: new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["sourceCount"] = sources.Count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["pageCount"] = pageCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["normalizedBytes"] = normalizedBytes.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["outputBytes"] = stagedOutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture)
                }));

            Report(progress, validated.Id, "publish", "Publishing the validated PDF", 0.93D);
            inputs.Dispose();
            Directory.Delete(extractionRoot, recursive: true);
            extractionRoot = null;
            cancellationToken.ThrowIfCancellationRequested();
            if (validated.OutputStream is { } provider) {
                ProviderPublicationOutcome outcome = await PublishProviderArtifactAsync(stagingPath, validated.OutputPath, provider,
                    validated.Limits.MaxOutputBytes, validated.PublicationGuard, () => {
                        File.Delete(stagingPath);
                        stagingPath = null;
                        Directory.Delete(providerStagingDirectory!, recursive: false);
                        providerStagingDirectory = null;
                    }, diagnostics, cancellationToken).ConfigureAwait(false);
                return new PdfAssemblyResult(validated.Id, outcome.Status,
                    outcome.Status is OfficeWorkflowStatus.Completed or OfficeWorkflowStatus.Canceled ? OfficeWorkflowFailureKind.None : OfficeWorkflowFailureKind.OutputFailed,
                    outcome.Status == OfficeWorkflowStatus.Completed ? outcome.PublishedLocation : null,
                    sourceCount, pageCount, inputBytes, outcome.OutputBytes, stopwatch.Elapsed, outcome.Summary, diagnostics, outcome.Recovery);
            }
            string publishedPath = await PublishAsync(stagingPath, validated.OutputPath, validated.FileConflict,
                validated.PublicationGuard, cancellationToken).ConfigureAwait(false);
            stagingPath = null;
            Report(progress, validated.Id, "complete", "Assembled PDF is ready", 1D);
            return new PdfAssemblyResult(
                validated.Id,
                OfficeWorkflowStatus.Completed,
                OfficeWorkflowFailureKind.None,
                publishedPath,
                sourceCount,
                pageCount,
                inputBytes,
                stagedOutputBytes,
                stopwatch.Elapsed,
                $"Assembled {sourceCount:N0} {(sourceCount == 1 ? "input" : "inputs")} into {pageCount:N0} PDF {(pageCount == 1 ? "page" : "pages")}.",
                diagnostics);
        } catch (OperationCanceledException error) when (cancellationToken.IsCancellationRequested) {
            if (error is WorkflowConversionCancellationException { DiagnosticsAdded: false } cancelledConversion)
                AddConversionDiagnostics(cancelledConversion.Evidence, diagnostics, cancelledConversion.ImportDiagnosticSources);
            ReportInputStagingCleanupFailure(error, diagnostics);
            inputs.Cleanup(diagnostics);
            CleanupAssemblyExtraction(ref extractionRoot, diagnostics);
            diagnostics.Add(WorkflowDiagnostics.Create(
                "Cancelled",
                "PDF assembly was cancelled before publication.",
                OfficeDiagnosticSeverity.Information,
                "cancel"));
            return new PdfAssemblyResult(
                validated?.Id ?? request.Id,
                OfficeWorkflowStatus.Canceled,
                OfficeWorkflowFailureKind.None,
                null,
                sourceCount,
                pageCount,
                inputBytes,
                0L,
                stopwatch.Elapsed,
                "Cancelled",
                diagnostics);
        } catch (Exception ex) when (ex is not OutOfMemoryException and not StackOverflowException) {
            Exception failure = ex is WorkflowConversionFailureException ? ex.InnerException! : ex;
            string message = WorkflowFailureText.Permission(failure) ?? ex.Message;
            AddImageCodecDiagnostic(failure, diagnostics, failureStage);
            ReportInputStagingCleanupFailure(failure, diagnostics);
            inputs.Cleanup(diagnostics);
            CleanupAssemblyExtraction(ref extractionRoot, diagnostics);
            if (ex is WorkflowConversionFailureException { DiagnosticsAdded: false } conversionFailure)
                AddConversionDiagnostics(conversionFailure.Evidence, diagnostics, conversionFailure.ImportDiagnosticSources);
            diagnostics.Add(WorkflowDiagnostics.Create(
                "PdfAssemblyFailed",
                message,
                OfficeDiagnosticSeverity.Error,
                GetDiagnosticStage(failureStage),
                CreateFailureDetails(failure)));
            return new PdfAssemblyResult(
                validated?.Id ?? request.Id,
                OfficeWorkflowStatus.Failed,
                ClassifyFailure(failure, failureStage),
                null,
                sourceCount,
                pageCount,
                inputBytes,
                0L,
                stopwatch.Elapsed,
                "PDF assembly failed: " + message,
                diagnostics) { Failure = failure };
        } finally {
            inputs.Cleanup(diagnostics);
            if (stagingPath is not null) TryDelete(stagingPath);
            if (providerStagingDirectory is not null) TryDeleteDirectory(providerStagingDirectory);
            CleanupAssemblyExtraction(ref extractionRoot, diagnostics);
        }
    }

    private static void CleanupAssemblyExtraction(ref string? path, List<OfficeDiagnostic> diagnostics) {
        if (path is null) return;
        string ownedPath = path;
        path = null;
        try { Directory.Delete(ownedPath, recursive: true); }
        catch (DirectoryNotFoundException) when (!File.Exists(ownedPath)) { }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
            diagnostics.Add(WorkflowDiagnostics.Create("InputStagingCleanupFailed",
                "Private assembly inputs could not be removed: " + error.Message,
                OfficeDiagnosticSeverity.Warning, "cleanup"));
        }
    }

    private static ValidatedAssemblyRequest ValidateAssemblyRequest(PdfAssemblyRequest request) {
        if ((request.Id == null || string.IsNullOrWhiteSpace(request.Id))) throw new ArgumentException("Request id cannot be empty.", nameof(request));
        if (request.Sources == null || request.Sources.Count == 0) throw new ArgumentException("At least one source is required.", nameof(request));
        if (request.Sources.Any(string.IsNullOrWhiteSpace)) throw new ArgumentException("Source paths cannot be empty.", nameof(request));
        if ((request.OutputPath == null || string.IsNullOrWhiteSpace(request.OutputPath))) throw new ArgumentException("Output path cannot be empty.", nameof(request));
        PdfAssemblyOptions options = (request.Options ?? throw new ArgumentException("Assembly options cannot be null.", nameof(request))).CloneAndValidate();
        if (request.Sources.Count > options.MaxSourceCount) {
            throw new OfficeLimitExceededException("workflow", "MaxSourceCount", options.MaxSourceCount, request.Sources.Count,
                $"Source count exceeds the configured {options.MaxSourceCount:N0}-item limit.");
        }
        string outputPath = request.OutputStream is null ? ValidateLocalOutput(request.OutputPath) : OfficeIMO.Internal.OfficeStorageIdentity.Normalize(request.OutputPath);
        EnsurePdfExtension(request.OutputStream?.Name ?? outputPath);
        if (request.OutputStream is not null && request.FileConflict != OfficeFileConflictPolicy.Replace) {
            throw new ArgumentException("A provider output requires the Replace policy after direct-write confirmation.", nameof(request));
        }
        var sourceStreams = new Dictionary<string, OfficeWorkflowStreamInput>(StringComparer.Ordinal);
        foreach (var item in request.SourceStreams ?? throw new ArgumentException("Source streams cannot be null.", nameof(request))) {
            if (!request.Sources.Contains(item.Key, StringComparer.Ordinal) || item.Value is null) {
                throw new ArgumentException("Each provider stream must identify a selected source.", nameof(request));
            }
            sourceStreams.Add(OfficeIMO.Internal.OfficeStorageIdentity.Normalize(item.Key), item.Value);
        }
        string[] sources = request.Sources.Select(OfficeIMO.Internal.OfficeStorageIdentity.Normalize).ToArray();
        var sourceDirectories = new Dictionary<string, OfficeWorkflowDirectoryInput>(StringComparer.Ordinal);
        foreach (var item in request.SourceDirectories ?? throw new ArgumentException("Source directories cannot be null.", nameof(request))) {
            string location = OfficeStorageIdentity.Normalize(item.Key);
            if (!request.Sources.Contains(item.Key, StringComparer.Ordinal) || item.Value is null || sourceStreams.ContainsKey(location))
                throw new ArgumentException("Each provider folder must identify a selected source without a file stream.", nameof(request));
            sourceDirectories.Add(location, item.Value);
        }
        if (sources.Any(path => sourceStreams.ContainsKey(path) || sourceDirectories.ContainsKey(path) || request.OutputStream is not null
                ? string.Equals(path, outputPath, StringComparison.Ordinal)
                : OfficeStorageIdentity.AreEquivalent(path, outputPath))) {
            throw new ArgumentException("The output PDF cannot also be an explicit input.", nameof(request));
        }
        foreach (string path in sources) {
            if (!sourceStreams.ContainsKey(path) && !sourceDirectories.ContainsKey(path) && !File.Exists(path) && !Directory.Exists(path)) {
                throw new FileNotFoundException("An assembly source does not exist.", path);
            }
        }
        if (!OfficeRuntimeCompatibility.IsDefined(request.FileConflict)) throw new ArgumentOutOfRangeException(nameof(request.FileConflict));
        if (!OfficeRuntimeCompatibility.IsDefined(request.OutputProfile)) throw new ArgumentOutOfRangeException(nameof(request.OutputProfile));
        OfficeOperationLimits limits = (request.Limits ?? throw new ArgumentException("Workflow limits cannot be null.", nameof(request))).CloneAndValidate();
        return new ValidatedAssemblyRequest(
            request.Id,
            sources,
            outputPath,
            request.FileConflict,
            request.OutputProfile,
            options,
            limits,
            CreatePdfLoadOptions(request.PdfPassword, limits.MaxInputBytes),
            CreatePdfLoadOptions(request.PdfPassword, limits.MaxOutputBytes),
            request.PublicationGuard,
            sourceStreams, OutputStream: request.OutputStream, SourceDirectories: sourceDirectories);
    }

    private static IReadOnlyList<AssemblySource> ExpandAssemblySources(
        ValidatedAssemblyRequest request,
        string extractionRoot,
        List<OfficeDiagnostic> diagnostics,
        out long inputBytes,
        CancellationToken cancellationToken) {
        var sources = new List<AssemblySource>();
        long expandedInputBytes = 0L;
        long archiveBytes = 0L;
        long archiveLimit = Math.Min(request.Options.MaxArchiveBytes, request.Limits.MaxInputBytes);
        var archiveBudget = new ArchiveOperationBudget(new ArchiveOperationLimits {
            MaxInputBytes = long.MaxValue, MaxEntryCount = request.Options.MaxDiscoveredEntries,
            MaxExpandedBytes = archiveLimit, MaxSelectedBytes = archiveLimit
        });
        int archiveIndex = 0;
        int discoveredEntryCount = 0;
        foreach (string input in request.Sources) {
            cancellationToken.ThrowIfCancellationRequested();
            if (Directory.Exists(input)) {
                string physicalRoot = OfficeWorkflowPathIdentity.ResolvePhysicalPath(input);
                List<string> files = [];
                try {
                    foreach (string file in OfficeRuntimeCompatibility.EnumerateFiles(input, "*", request.Options.IncludeSubdirectories)) {
                        cancellationToken.ThrowIfCancellationRequested();
                        CountDiscoveredEntry();
                        files.Add(file);
                    }
                } catch (UnauthorizedAccessException ex) {
                    throw new IOException("A source folder could not be enumerated safely: " + input, ex);
                }
                StringComparer pathComparer = OfficeWorkflowPathIdentity.GetComparer(input);
                HtmlDependencyDiscovery dependencyDiscovery = FindReferencedHtmlDependencies(
                    files,
                    physicalRoot,
                    request.Limits.MaxInputBytes,
                    pathComparer,
                    cancellationToken);
                AddInputBytes(dependencyDiscovery.TotalBytes);
                foreach (string file in files
                             .OrderBy(static path => path, pathComparer)
                             .ThenBy(static path => path, StringComparer.Ordinal)) {
                    if (IsAssemblyOutputCandidate(file, request.OutputPath, request.FileConflict)) continue;
                    if (dependencyDiscovery.Paths.Contains(Path.GetFullPath(file))) continue;
                    AddDiscoveredSource(file, input, discovered: true, physicalRoot, dependencyDiscovery.Snapshots);
                }
            } else {
                string sourceDirectory = Path.GetDirectoryName(input)!;
                string physicalRoot = OfficeWorkflowPathIdentity.ResolvePhysicalPath(sourceDirectory);
                IReadOnlyDictionary<string, byte[]>? dependencySnapshots = null;
                string extension = Path.GetExtension(input);
                if (string.Equals(extension, ".html", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(extension, ".htm", StringComparison.OrdinalIgnoreCase)) {
                    StringComparer pathComparer = OfficeWorkflowPathIdentity.GetComparer(sourceDirectory);
                    string fullInputPath = Path.GetFullPath(input);
                    HtmlDependencyDiscovery dependencyDiscovery = FindReferencedHtmlDependencies(
                        [fullInputPath],
                        physicalRoot,
                        request.Limits.MaxInputBytes,
                        pathComparer,
                        cancellationToken,
                        discoverReferencedFiles: true);
                    AddInputBytes(dependencyDiscovery.TotalBytes);
                    dependencySnapshots = dependencyDiscovery.Snapshots;
                }
                string origin = request.SourceLocations?.GetValueOrDefault(input) ?? input;
                AddDiscoveredSource(input, origin, discovered: false, physicalRoot, dependencySnapshots);
            }
        }
        if (sources.Count == 0) throw new InvalidOperationException("No supported documents were found in the requested sources.");
        inputBytes = expandedInputBytes;
        return sources;

        void AddDiscoveredSource(
            string path,
            string origin,
            bool discovered,
            string physicalRoot,
            IReadOnlyDictionary<string, byte[]>? dependencySnapshots = null) {
            cancellationToken.ThrowIfCancellationRequested();
            string name = request.SourceStreams.TryGetValue(path, out OfficeWorkflowStreamInput? stream) ? stream.Name : Path.GetFileName(path);
            if (IsAssemblyArchive(name)) {
                archiveIndex++;
                ExpandArchive(path, name, origin, archiveIndex, physicalRoot, discovered);
                return;
            }
            if (!TryClassifyAssemblySource(path, out AssemblySourceKind kind, out OfficeWorkflowRoute? route)) {
                if (discovered && request.Options.IgnoreDiscoveredUnsupportedFiles) return;
                throw new NotSupportedException("No PDF assembly intake route is available for '" + path + "'.");
            }
            Add(CaptureSource(path, origin, name, kind, route, physicalRoot, dependencySnapshots));
        }

        void ExpandArchive(string archivePath, string archiveName, string origin, int index, string physicalRoot, bool discovered) {
            using FileStream archiveStream = OfficeWorkflowPathIdentity.OpenRegularFileForRead(
                archivePath,
                physicalRoot,
                AssemblyInputBufferSize);
            long archiveFileBytes = archiveStream.Length;
            EnforceInputLimit(archivePath, archiveFileBytes, request.Limits);
            int remainingDiscoveryCapacity = request.Options.MaxDiscoveredEntries - discoveredEntryCount;
            // Inspection requires a positive entry limit. An empty bundle still fits at zero remaining capacity.
            int preflightLimit = Math.Max(1, Math.Min(request.Options.MaxArchiveEntries, remainingDiscoveryCapacity));
            long expandedBeforeOpen = archiveBudget.Usage.ExpandedBytes;
            using ArchiveReader archive = OpenBundle();
            ArchiveFormat format = archive.Format;
            bool compressedTar = format.Container == ArchiveContainer.Tar && format.Compression is ArchiveCompression.GZip
                or ArchiveCompression.Zstandard or ArchiveCompression.Xz or ArchiveCompression.Lzip or ArchiveCompression.Lz4
                or ArchiveCompression.BZip2;
            if (!compressedTar && format != ArchiveFormat.Tar && format.Container is not (ArchiveContainer.Zip or ArchiveContainer.Rar5
                    or ArchiveContainer.RarLegacy or ArchiveContainer.SevenZip))
                throw new NotSupportedException("The selected document bundle format is not supported.");
            if (archive.Entries.Count > remainingDiscoveryCapacity) throw DiscoveryLimit();
            discoveredEntryCount = checked(discoveredEntryCount + archive.Entries.Count);
            IReadOnlyList<string?> portablePaths = archive.GetPortablePaths(normalizeContainedZipPaths: true, cancellationToken);
            if (compressedTar)
                CheckRatio(archive.ResourceUsage.ExpandedBytes - expandedBeforeOpen, archiveFileBytes);

            string destinationRoot = Path.Combine(extractionRoot, "archive-" + index.ToString("D4", System.Globalization.CultureInfo.InvariantCulture));
            Directory.CreateDirectory(destinationRoot);
            string physicalDestinationRoot = OfficeWorkflowPathIdentity.ResolvePhysicalPath(destinationRoot);

            var extractedFiles = new List<string>();
            var archiveSources = new List<AssemblySource>();
            var archiveDependencyOnlyEntries = new List<(string Path, string DisplayName)>();
            var selection = new List<(int Ordinal, string Path, string DisplayName, AssemblySourceKind? Kind, OfficeWorkflowRoute? Route)>();
            bool zip = archive.Format == ArchiveFormat.Zip;
            bool groupedRar = archive.HasRarGroupedReads;
            bool ignoreUnsupportedLegacy = archive.Format == ArchiveFormat.RarLegacy && discovered && request.Options.IgnoreDiscoveredUnsupportedFiles;
            long archiveBytesBeforeSelection = archiveBytes;
            foreach (ArchiveEntry entry in archive.Entries
                         .OrderBy(item => zip ? item.RawName : portablePaths[item.Ordinal], StringComparer.OrdinalIgnoreCase)
                         .ThenBy(item => zip ? item.RawName : portablePaths[item.Ordinal], StringComparer.Ordinal)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (entry.IsDirectory) continue;
                string path = portablePaths[entry.Ordinal]!;
                if (zip ? path.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) : IsAssemblyArchive(path))
                    throw new InvalidDataException("Nested archive bundles are not expanded.");
                string name = Path.GetFileName(path);
                bool isAssemblySource = TryClassifyAssemblySource(name, out AssemblySourceKind kind, out OfficeWorkflowRoute? route);
                bool isPotentialHtmlDependency = OfficeHtmlResourceResolver.IsSupportedDependency(name);
                if (!isAssemblySource && !isPotentialHtmlDependency && !request.Options.IgnoreDiscoveredUnsupportedFiles) {
                    throw new NotSupportedException("No PDF assembly intake route is available for archive entry '" + path + "'.");
                }
                if (!isAssemblySource && !isPotentialHtmlDependency) continue;
                if (entry.Kind != ArchiveEntryKind.File)
                    throw new InvalidDataException("An assembly archive entry is a link or other special member: " + path);
                if (ignoreUnsupportedLegacy && entry.Diagnostic?.Code is RarLegacyArchive.CompressionDiagnostic or RarLegacyArchive.EncryptionDiagnostic
                    or "RAR_LEGACY_STORED_VERSION")
                    continue;
                if (entry.Length > request.Options.MaxArchiveEntryBytes)
                    throw new OfficeLimitExceededException("workflow", "MaxArchiveEntryBytes", request.Options.MaxArchiveEntryBytes, message: "An archive entry exceeds the configured uncompressed-size limit.");
                if (entry.FolderCompressedBytes is long packedFolder) CheckRatio(entry.FolderExpandedBytes!.Value, packedFolder);
                else if (!groupedRar && entry.CompressedLength is long packedMember) CheckRatio(entry.Length, packedMember);
                archiveBytes = checked(archiveBytes + entry.Length);
                if (archiveBytes > archiveLimit) {
                    throw new OfficeLimitExceededException("workflow",
                        archiveLimit < request.Options.MaxArchiveBytes ? "MaxInputBytes" : "MaxArchiveBytes", archiveLimit, message: "Expanded archive content exceeds the configured aggregate input limit.");
                }
                selection.Add((entry.Ordinal, path, zip ? entry.RawName : path, isAssemblySource ? kind : null, route));
            }
            if (groupedRar) {
                foreach (var group in selection.GroupBy(item => archive.RarReadGroup(item.Ordinal))) {
                    ArchiveReadPlan plan = archive.PlanRead(group.Select(item => item.Ordinal).ToArray(), cancellationToken);
                    CheckRatio(plan.DecodedBytes, plan.CompressedPayloadBytes);
                }
            }
            int[] selectedOrdinals = selection.Select(item => item.Ordinal).ToArray();
            using ArchiveReadBatch verified = ignoreUnsupportedLegacy
                ? archive.ReadDiscoveredLegacyRarMembersToTemporaryStorage(selectedOrdinals, archiveLimit, cancellationToken)
                : archive.ReadMembers(selectedOrdinals, archiveLimit, ArchiveMemberStorage.TemporaryFile, cancellationToken: cancellationToken);
            if (verified.Members.Count != selection.Count) {
                archiveBytes = checked(archiveBytesBeforeSelection + verified.SelectedBytes);
                if (verified.Members.Count == 0) return;
                var verifiedOrdinals = new HashSet<int>(verified.Members.Select(member => member.Entry.Ordinal));
                selection.RemoveAll(item => !verifiedOrdinals.Contains(item.Ordinal));
            }
            for (int selectedIndex = 0; selectedIndex < selection.Count; selectedIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                var (_, path, displayName, kind, route) = selection[selectedIndex];
                string destination = Path.Combine(destinationRoot, path.Replace('/', Path.DirectorySeparatorChar));
                Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
                using (FileStream target = new(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                    CopyVerified(verified.Members[selectedIndex].Content, target, cancellationToken);
                }
                extractedFiles.Add(destination);
                if (kind.HasValue) {
                    archiveSources.Add(CaptureSource(destination, origin, displayName, kind.Value, route, physicalDestinationRoot));
                } else {
                    archiveDependencyOnlyEntries.Add((destination, displayName));
                }
            }
            HtmlDependencyDiscovery dependencyDiscovery = FindReferencedHtmlDependencies(
                extractedFiles,
                physicalDestinationRoot,
                request.Limits.MaxInputBytes,
                OfficeWorkflowPathIdentity.GetComparer(destinationRoot),
                cancellationToken);
            AddInputBytes(dependencyDiscovery.TotalBytes);
            if (!request.Options.IgnoreDiscoveredUnsupportedFiles) {
                foreach ((string path, string displayName) in archiveDependencyOnlyEntries) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!dependencyDiscovery.Paths.Contains(Path.GetFullPath(path))) {
                        throw new NotSupportedException("No PDF assembly intake route is available for archive entry '" + displayName + "'.");
                    }
                }
            }
            foreach (AssemblySource source in archiveSources) {
                if (!dependencyDiscovery.Paths.Contains(Path.GetFullPath(source.Path))) {
                    Add(string.Equals(source.Route?.Id, "html-pdf", StringComparison.Ordinal)
                        ? source with { HtmlDependencySnapshots = dependencyDiscovery.Snapshots }
                        : source);
                }
            }
            diagnostics.Add(WorkflowDiagnostics.Create(
                "ArchiveExpanded",
                "A source archive was inventory-checked and its selected members verified.",
                stage: "discover",
                details: new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["archive"] = archiveName, ["format"] = archive.Format.ToString(),
                    ["entryCount"] = archive.Entries.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)
                }));

            ArchiveReader OpenBundle() {
                try {
                    return ArchiveReader.Open(archiveStream, new ArchiveReaderOptions {
                        MaxInputBytes = request.Limits.MaxInputBytes, MaxEntryCount = preflightLimit,
                        ZipLegacyCodePage = 65001, DeferZipExpansionLimitsUntilRead = true,
                        DeferSevenZipEntrySizeLimitUntilRead = true,
                        DeferTarEntrySizeLimitUntilRead = true,
                        DeferRar5EntrySizeLimitUntilRead = true,
                        DeferRarLegacyEntrySizeLimitUntilRead = discovered && request.Options.IgnoreDiscoveredUnsupportedFiles,
                        MaxEntryBytes = request.Options.MaxArchiveEntryBytes, MaxExpandedBytes = archiveLimit,
                        MaxTemporaryBytes = archiveLimit, OperationBudget = archiveBudget
                    }, cancellationToken);
                } catch (OfficeLimitExceededException ex) when (ex.LimitName == nameof(ArchiveReaderOptions.MaxEntryCount)) {
                    if (remainingDiscoveryCapacity < request.Options.MaxArchiveEntries) throw DiscoveryLimit(ex);
                    throw new OfficeLimitExceededException("workflow", "MaxArchiveEntries", request.Options.MaxArchiveEntries, message: $"Archive '{archiveName}' exceeds the configured {request.Options.MaxArchiveEntries:N0}-entry limit.", innerException: ex);
                } catch (OfficeLimitExceededException ex) when (ex.LimitName == "Operation." + nameof(ArchiveReaderOptions.MaxEntryCount)) {
                    throw DiscoveryLimit(ex);
                }
            }

            OfficeLimitExceededException DiscoveryLimit(Exception? inner = null) =>
                new("workflow", "MaxDiscoveredEntries", request.Options.MaxDiscoveredEntries,
                    message: $"Discovered entry count exceeds the configured {request.Options.MaxDiscoveredEntries:N0}-item limit.", innerException: inner);

            void CheckRatio(long expanded, long packed) {
                if (expanded > 0 && (packed == 0 || (double)expanded / packed > request.Options.MaxArchiveCompressionRatio))
                    throw new OfficeLimitExceededException("workflow", "MaxArchiveCompressionRatio", null, message: "An archive entry exceeds the configured compression-ratio limit.");
            }
        }

        void Add(AssemblySource source) {
            if (sources.Count >= request.Options.MaxSourceCount) {
                throw new OfficeLimitExceededException("workflow", "MaxSourceCount", request.Options.MaxSourceCount, message: $"Expanded source count exceeds the configured {request.Options.MaxSourceCount:N0}-item limit.");
            }
            AddInputBytes(source.SizeBytes);
            sources.Add(source);
        }

        void AddInputBytes(long bytes) {
            expandedInputBytes = checked(expandedInputBytes + bytes);
            if (expandedInputBytes > request.Limits.MaxInputBytes) {
                throw new OfficeLimitExceededException("workflow", "MaxInputBytes", request.Limits.MaxInputBytes, message: $"Expanded inputs total {expandedInputBytes:N0} bytes, above the configured {request.Limits.MaxInputBytes:N0}-byte limit.");
            }
        }

        AssemblySource CaptureSource(
            string path,
            string origin,
            string displayName,
            AssemblySourceKind kind,
            OfficeWorkflowRoute? route,
            string physicalRoot,
            IReadOnlyDictionary<string, byte[]>? dependencySnapshots = null) {
            using FileStream stream = OfficeWorkflowPathIdentity.OpenRegularFileForRead(
                path,
                physicalRoot,
                AssemblyInputBufferSize);
            long size = stream.Length;
            EnforceInputLimit(path, size, request.Limits);
            string identity = OfficeWorkflowPathIdentity.GetPhysicalIdentityKey(path, stream);
            string contentSha256 = ComputeAssemblySourceSha256(stream, cancellationToken);
            IReadOnlyDictionary<string, byte[]>? htmlDependencySnapshots =
                string.Equals(route?.Id, "html-pdf", StringComparison.Ordinal) ? dependencySnapshots : null;
            return new AssemblySource(path, origin, displayName, kind, route, size, physicalRoot, identity, contentSha256, htmlDependencySnapshots);
        }

        void CountDiscoveredEntry() {
            cancellationToken.ThrowIfCancellationRequested();
            discoveredEntryCount = checked(discoveredEntryCount + 1);
            if (discoveredEntryCount > request.Options.MaxDiscoveredEntries) {
                throw new OfficeLimitExceededException("workflow", "MaxDiscoveredEntries", request.Options.MaxDiscoveredEntries, message: $"Discovered entry count exceeds the configured {request.Options.MaxDiscoveredEntries:N0}-item limit.");
            }
        }
    }

    private static HtmlDependencyDiscovery FindReferencedHtmlDependencies(
        IReadOnlyCollection<string> files,
        string physicalRoot,
        long maximumInputBytes,
        StringComparer pathComparer,
        CancellationToken cancellationToken,
        bool discoverReferencedFiles = false) {
        var candidates = new Dictionary<string, string>(pathComparer);
        var htmlFiles = new List<string>();
        foreach (string file in files) {
            cancellationToken.ThrowIfCancellationRequested();
            string fullPath = Path.GetFullPath(file);
            if (OfficeHtmlResourceResolver.IsSupportedDependency(fullPath)) {
                candidates[fullPath] = fullPath;
            }
            string extension = Path.GetExtension(fullPath);
            if (string.Equals(extension, ".html", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(extension, ".htm", StringComparison.OrdinalIgnoreCase)) {
                htmlFiles.Add(fullPath);
            }
        }

        var referenced = new HashSet<string>(pathComparer);
        var snapshots = new Dictionary<string, byte[]>(pathComparer);
        long referencedBytes = 0L;
        var pendingStylesheets = new Queue<(string Path, int Depth)>();
        var processedStylesheets = new HashSet<string>(pathComparer);
        foreach (string htmlPath in htmlFiles) {
            cancellationToken.ThrowIfCancellationRequested();
            byte[] htmlBytes = ReadDependencyBytes(htmlPath);
            AddManifestReferences(
                HtmlResourcePipeline.BuildManifest(
                    DecodeHtmlInput(htmlBytes, cancellationToken),
                    OfficeHtmlResourceResolver.CreatePdfResourcePipelineOptions(new Uri(htmlPath))),
                pendingStylesheets);
        }
        while (pendingStylesheets.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            (string stylesheetPath, int depth) = pendingStylesheets.Dequeue();
            if (!processedStylesheets.Add(stylesheetPath)) continue;
            byte[] cssBytes = snapshots[stylesheetPath];
            if (!HtmlResourcePipeline.TryDecodeStylesheet(cssBytes, contentType: null, out string css)) continue;
            HtmlResourceManifest manifest = HtmlResourcePipeline.BuildStylesheetManifest(
                css,
                new Uri(stylesheetPath),
                OfficeHtmlResourceResolver.CreatePdfResourcePipelineOptions());
            AddManifestReferences(manifest, pendingStylesheets, depth + 1);
        }
        return new HtmlDependencyDiscovery(referenced, snapshots, referencedBytes);

        byte[] ReadDependencyBytes(string path) {
            using FileStream stream = OfficeWorkflowPathIdentity.OpenRegularFileForRead(
                path,
                physicalRoot,
                AssemblyInputBufferSize);
            return OfficeWorkflowInputReader.ReadAllBytes(
                stream,
                Path.GetFileName(path),
                maximumInputBytes,
                cancellationToken);
        }

        void AddManifestReferences(
            HtmlResourceManifest manifest,
            Queue<(string Path, int Depth)> stylesheets,
            int stylesheetDepth = 0) {
            foreach (HtmlResourceReference resource in manifest.Resources) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!resource.IsAllowed || !IsLoadableHtmlDependency(resource.Kind) ||
                    !Uri.TryCreate(resource.ResolvedSource, UriKind.Absolute, out Uri? uri) ||
                    !uri.IsFile) {
                    continue;
                }
                string fullPath = Path.GetFullPath(uri.LocalPath);
                if (!TryGetCandidate(fullPath, out string? candidate)) continue;
                if (referenced.Add(candidate)) {
                    if (referenced.Count > OfficeHtmlResourceResolver.MaximumReferencedResourceCount) {
                        throw new InvalidOperationException(
                            $"Referenced HTML resource count exceeds the configured {OfficeHtmlResourceResolver.MaximumReferencedResourceCount:N0}-item limit.");
                    }
                    byte[] snapshot = ReadDependencyBytes(candidate);
                    referencedBytes = checked(referencedBytes + snapshot.LongLength);
                    if (referencedBytes > maximumInputBytes) {
                        throw new OfficeLimitExceededException("workflow", "MaxInputBytes", maximumInputBytes, message: $"Referenced HTML dependencies total {referencedBytes:N0} bytes, above the configured {maximumInputBytes:N0}-byte limit.");
                    }
                    snapshots[candidate] = snapshot;
                }
                if (resource.Kind == HtmlResourceKind.Stylesheet &&
                    string.Equals(Path.GetExtension(candidate), ".css", StringComparison.OrdinalIgnoreCase)) {
                    if (stylesheetDepth > OfficeHtmlResourceResolver.MaximumStylesheetImportDepth) {
                        throw new InvalidOperationException(
                            $"Referenced HTML stylesheet import depth exceeds the configured {OfficeHtmlResourceResolver.MaximumStylesheetImportDepth:N0}-level limit.");
                    }
                    stylesheets.Enqueue((candidate, stylesheetDepth));
                }
            }
        }

        bool TryGetCandidate(string fullPath, out string candidate) {
            if (candidates.TryGetValue(fullPath, out string? knownCandidate)) {
                candidate = knownCandidate;
                return true;
            }
            candidate = string.Empty;
            if (!discoverReferencedFiles ||
                !OfficeHtmlResourceResolver.IsSupportedDependency(fullPath) ||
                !File.Exists(fullPath)) {
                return false;
            }
            try {
                if (!OfficeWorkflowPathIdentity.IsSameOrDescendant(fullPath, physicalRoot)) return false;
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                return false;
            }
            candidate = fullPath;
            candidates[fullPath] = fullPath;
            return true;
        }

        static bool IsLoadableHtmlDependency(HtmlResourceKind kind) =>
            kind is HtmlResourceKind.Image or HtmlResourceKind.Stylesheet or HtmlResourceKind.Font;
    }

    private sealed record HtmlDependencyDiscovery(
        HashSet<string> Paths,
        IReadOnlyDictionary<string, byte[]> Snapshots,
        long TotalBytes);

    private static bool IsAssemblyOutputCandidate(
        string path,
        string requestedOutputPath,
        OfficeFileConflictPolicy conflictPolicy) {
        string? localOutputPath = OfficeStorageIdentity.GetLocalPath(requestedOutputPath);
        if (localOutputPath is null) return false;
        requestedOutputPath = localOutputPath;
        if (OfficeWorkflowPathIdentity.AreEquivalent(path, requestedOutputPath)) return true;
        if (conflictPolicy != OfficeFileConflictPolicy.Rename) return false;

        string fullPath = Path.GetFullPath(path);
        string outputPath = Path.GetFullPath(requestedOutputPath);
        string? parent = Path.GetDirectoryName(outputPath);
        if (parent is null || !OfficeWorkflowPathIdentity.AreEquivalent(Path.GetDirectoryName(fullPath)!, parent)) return false;
        if (!string.Equals(Path.GetExtension(fullPath), Path.GetExtension(outputPath), OfficeWorkflowPathIdentity.GetComparison(parent))) return false;

        string outputStem = Path.GetFileNameWithoutExtension(outputPath);
        string candidateStem = Path.GetFileNameWithoutExtension(fullPath);
        if (!candidateStem.StartsWith(outputStem + " (", OfficeWorkflowPathIdentity.GetComparison(parent)) ||
            !candidateStem.EndsWith(")", StringComparison.Ordinal)) {
            return false;
        }
        string suffix = candidateStem.Substring(outputStem.Length + 2, candidateStem.Length - outputStem.Length - 3);
        return int.TryParse(
            suffix,
            System.Globalization.NumberStyles.None,
            System.Globalization.CultureInfo.InvariantCulture,
            out int value) && value > 0;
    }

    // Inspection runs before the first part or merge is attempted. Keep the
    // permission check, but report the same blocked plan as the PDF operation.
    private static PdfDocumentInfo InspectCompositionSource(PdfDocument source, PdfMutationOperation operation, CancellationToken cancellationToken) {
        try {
            return source.Inspect(cancellationToken);
        } catch (PdfPermissionDeniedException denial) {
            PdfMutationPlan plan = source.PlanMutation(operation, cancellationToken: cancellationToken);
            if (!plan.CanExecute) throw new PdfMutationBlockedException(plan, denial);
            throw;
        }
    }

    private static PdfDocument NormalizeAssemblySource(
        AssemblySource source,
        ValidatedAssemblyRequest request,
        long maximumNormalizedBytes,
        bool merging,
        List<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        using FileStream inputStream = OfficeWorkflowPathIdentity.OpenRegularFileForRead(
            source.Path,
            source.PhysicalRoot,
            AssemblyInputBufferSize);
        string observedIdentity = OfficeWorkflowPathIdentity.GetPhysicalIdentityKey(source.Path, inputStream);
        if (!string.Equals(observedIdentity, source.PhysicalIdentityKey, StringComparison.Ordinal) ||
            inputStream.Length != source.SizeBytes) {
            throw new InvalidDataException("An assembly source changed after discovery: " + source.DisplayName);
        }
        byte[] input = OfficeWorkflowInputReader.ReadAllBytes(
            inputStream,
            source.DisplayName,
            request.Limits.MaxInputBytes,
            cancellationToken);
        string observedContentSha256 = OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(input));
        if (!string.Equals(observedContentSha256, source.ContentSha256, StringComparison.Ordinal)) {
            throw new InvalidDataException("An assembly source changed after discovery: " + source.DisplayName);
        }
        switch (source.Kind) {
            case AssemblySourceKind.Pdf:
                PdfDocument opened = PdfDocument.Load(input, request.PdfLoadOptions);
                _ = merging
                    ? InspectCompositionSource(opened, PdfMutationOperation.MergeDocuments, cancellationToken)
                    : opened.Inspect(request.PdfLoadOptions, cancellationToken);
                AddAssemblySourceDiagnostic(source, "PDF pages retained", diagnostics);
                return opened;
            case AssemblySourceKind.Image:
                PdfDocument imageDocument = PdfDocument.CreateFromImages(
                    [new PdfImageDocumentSource(input, source.DisplayName)],
                    request.Options.ImageOptions,
                    cancellationToken);
                AddAssemblySourceDiagnostic(source, "Image composed as one PDF page", diagnostics);
                return imageDocument;
            case AssemblySourceKind.Office:
                var conversionRequest = new ValidatedRequest(
                    request.Id,
                    OfficeWorkflowOperation.Convert,
                    source.Path,
                    ComparisonPath: null,
                    OutputPath: null,
                    source.Route,
                    request.FileConflict,
                    request.OutputProfile,
                    new OfficeOperationLimits {
                        MaxInputBytes = request.Limits.MaxInputBytes,
                        MaxOutputBytes = maximumNormalizedBytes,
                        MaxXmlCharactersInPart = request.Limits.MaxXmlCharactersInPart
                    },
                    request.PdfLoadOptions,
                    request.PdfLoadOptions,
                    CreatePdfLoadOptions(request.PdfLoadOptions.Password, maximumNormalizedBytes));
                OperationArtifact artifact = Convert(
                    conversionRequest,
                    input,
                    diagnostics,
                    cancellationToken,
                    emitHtmlTaggedStructure: source.Route?.Id != "html-pdf" && source.Route?.Id != "chm-pdf",
                    htmlResourceSnapshots: source.HtmlDependencySnapshots);
                if (artifact.Bytes == null) throw new InvalidOperationException("An Office input did not produce PDF bytes.");
                AddAssemblySourceDiagnostic(source, "Office document normalized to PDF", diagnostics);
                return PdfDocument.Load(artifact.Bytes, conversionRequest.OutputPdfLoadOptions);
            default:
                throw new ArgumentOutOfRangeException(nameof(source));
        }
    }

    private static bool TryClassifyAssemblySource(
        string path,
        out AssemblySourceKind kind,
        out OfficeWorkflowRoute? route) {
        string extension = Path.GetExtension(path);
        if (string.Equals(extension, ".pdf", StringComparison.OrdinalIgnoreCase)) {
            kind = AssemblySourceKind.Pdf;
            route = null;
            return true;
        }
        if (AssemblyImageExtensions.Contains(extension)) {
            kind = AssemblySourceKind.Image;
            route = null;
            return true;
        }
        route = AssemblyOfficeRoutes.TryGetValue(extension, out string? routeId)
            ? OfficeWorkflowCatalog.Find(routeId)
            : null;
        if (route != null) {
            kind = AssemblySourceKind.Office;
            return true;
        }
        kind = default;
        return false;
    }

    private static void AddAssemblySourceDiagnostic(
        AssemblySource source,
        string action,
        ICollection<OfficeDiagnostic> diagnostics) {
        diagnostics.Add(WorkflowDiagnostics.Create(
            "AssemblySourceNormalized",
            action + ": " + source.DisplayName,
            stage: "normalize",
            details: new Dictionary<string, string>(StringComparer.Ordinal) {
                ["name"] = source.DisplayName,
                ["kind"] = source.Kind.ToString(),
                ["origin"] = Path.GetFileName(source.Origin),
                ["bytes"] = source.SizeBytes.ToString(System.Globalization.CultureInfo.InvariantCulture)
            }));
    }

    private static void CopyVerified(Stream source, Stream target, CancellationToken cancellationToken) {
        byte[] buffer = new byte[81_920];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = source.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            target.Write(buffer, 0, read);
        }
    }

    private enum AssemblySourceKind {
        Pdf,
        Image,
        Office
    }

    private static string ComputeAssemblySourceSha256(FileStream stream, CancellationToken cancellationToken) {
        stream.Position = 0L;
        using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = new byte[AssemblyInputBufferSize];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            hash.AppendData(buffer, 0, read);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeRuntimeCompatibility.ToHexString(hash.GetHashAndReset());
    }

    private sealed record AssemblySource(
        string Path,
        string Origin,
        string DisplayName,
        AssemblySourceKind Kind,
        OfficeWorkflowRoute? Route,
        long SizeBytes,
        string PhysicalRoot,
        string PhysicalIdentityKey,
        string ContentSha256,
        IReadOnlyDictionary<string, byte[]>? HtmlDependencySnapshots);

    private sealed record ValidatedAssemblyRequest(
        string Id,
        IReadOnlyList<string> Sources,
        string OutputPath,
        OfficeFileConflictPolicy FileConflict,
        OfficeConversionProfile OutputProfile,
        PdfAssemblyOptions Options,
        OfficeOperationLimits Limits,
        PdfLoadOptions PdfLoadOptions,
        PdfLoadOptions OutputPdfLoadOptions,
        IOfficePublicationGuard? PublicationGuard,
        IReadOnlyDictionary<string, OfficeWorkflowStreamInput> SourceStreams,
        IReadOnlyDictionary<string, string>? SourceLocations = null,
        OfficeWorkflowStreamOutput? OutputStream = null,
        IReadOnlyDictionary<string, OfficeWorkflowDirectoryInput>? SourceDirectories = null);
}
