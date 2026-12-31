using OfficeIMO.Epub;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using OfficeIMO.Drawing;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Email;
using OfficeIMO.Reader.Pdf;
using OfficeIMO.Tool.Commands.Convert;
using OfficeIMO.Tool.Commands.Reader;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal const int DefaultInspectOutputCharacters = 2_000;
    internal const int DefaultSearchOutputCharacters = 6_000;
    internal const int DefaultFetchOutputCharacters = 8_000;
    internal const int DefaultCapabilitiesOutputCharacters = 4_000;
    internal const int MinimumOutputCharacters = 512;
    internal const int MaximumOutputCharacters = 64_000;
    internal const int MaximumSearchResults = 25;
    internal const int MaximumSearchCursor = 10_000;

    private static readonly EmailStoreItemReadParts AgentEmailParts =
        EmailStoreItemReadParts.Metadata |
        EmailStoreItemReadParts.Bodies |
        EmailStoreItemReadParts.Recipients |
        EmailStoreItemReadParts.AttachmentMetadata;

    private readonly AgentPathPolicy _pathPolicy;
    private readonly AgentSourceRegistry _registry;
    private readonly OfficeIMO.Ocr.OcrEngineCatalog _pdfOcrCatalog;
    private readonly IReadOnlyDictionary<string, string> _pdfOcrProviderOptions;
    private readonly HashSet<string> _pdfPasswordEnvironmentVariables;
    private readonly HashSet<Uri> _pdfTimestampServers;

    internal OfficeImoAgentService(
        AgentPathPolicy? pathPolicy = null,
        AgentSourceRegistry? registry = null,
        OfficeIMO.Ocr.OcrEngineCatalog? pdfOcrCatalog = null,
        IReadOnlyDictionary<string, string>? pdfOcrProviderOptions = null,
        IReadOnlyCollection<string>? pdfPasswordEnvironmentVariables = null,
        IReadOnlyCollection<string>? pdfTimestampServers = null) {
        _pathPolicy = pathPolicy ?? AgentPathPolicy.FromEnvironment();
        _registry = registry ?? new AgentSourceRegistry(_pathPolicy);
        _pdfOcrCatalog = pdfOcrCatalog ?? new OfficeIMO.Ocr.OcrEngineCatalog();
        _pdfOcrProviderOptions = new Dictionary<string, string>(pdfOcrProviderOptions ?? new Dictionary<string, string>(), StringComparer.Ordinal);
        _pdfPasswordEnvironmentVariables = new(pdfPasswordEnvironmentVariables ?? [],
            OperatingSystem.IsWindows() ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal);
        _pdfTimestampServers = (pdfTimestampServers ?? []).Select(TimestampServer.ParseAddress).ToHashSet();
        if (_pdfPasswordEnvironmentVariables.Count > 32 || _pdfPasswordEnvironmentVariables.Any(name => !PdfWorkflowSettings.IsPasswordEnvironmentVariableName(name)))
            throw new AgentUsageException("Admit at most 32 simple PDF password environment-variable names.");
    }

    internal async Task<AgentInspectResult> InspectAsync(
        string path,
        int maxOutputCharacters = DefaultInspectOutputCharacters,
        CancellationToken cancellationToken = default) {
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        string inputPath = _pathPolicy.ResolveInput(path);
        AgentSourceRegistration? source = IsIWorkPackage(inputPath) ? null : _registry.Register(inputPath, cancellationToken);
        AgentInspectResult result;
        if (source != null && IsEmailStoreSource(source)) {
            result = InspectEmailStore(source, maxOutputCharacters, cancellationToken);
        } else {
            var captured = await ReadDocumentSourceAsync(inputPath, source, cancellationToken).ConfigureAwait(false);
            result = CreateDocumentInspectResult(captured.Source, captured.Document, maxOutputCharacters);
        }
        TrimInspect(result, maxOutputCharacters);
        return result;
    }

    internal async Task<AgentSearchResult> SearchAsync(
        string path,
        string? query = null,
        string? subject = null,
        string? sender = null,
        string? folderId = null,
        DateTimeOffset? since = null,
        DateTimeOffset? before = null,
        bool? hasAttachments = null,
        bool? isRead = null,
        bool includeDescendants = false,
        int take = 10,
        int cursor = 0,
        int maxOutputCharacters = DefaultSearchOutputCharacters,
        CancellationToken cancellationToken = default) {
        ValidateSearchBounds(take, cursor);
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        string inputPath = _pathPolicy.ResolveInput(path);
        AgentSourceRegistration? source = IsIWorkPackage(inputPath) ? null : _registry.Register(inputPath, cancellationToken);
        AgentSearchResult result;
        if (source != null && IsEmailStoreSource(source)) {
            result = SearchEmailStore(
                source,
                query,
                subject,
                sender,
                folderId,
                since,
                before,
                hasAttachments,
                isRead,
                includeDescendants,
                take,
                cursor,
                cancellationToken);
        } else {
            if (string.IsNullOrWhiteSpace(query)) {
                throw new AgentUsageException("Document search requires a non-empty query.");
            }
            if (subject != null || sender != null || folderId != null || since.HasValue ||
                before.HasValue || hasAttachments.HasValue || isRead.HasValue || includeDescendants) {
                throw new AgentUsageException(
                    "Email-store filters are only valid for PST, OST, OLM, EMLX, Mbox, MBX, or mailbox directories.");
            }
            var captured = await ReadDocumentSourceAsync(inputPath, source, cancellationToken).ConfigureAwait(false);
            result = SearchDocument(captured.Source, captured.Document, query!, take, cursor, cancellationToken);
        }
        TrimSearch(result, maxOutputCharacters, cursor);
        return result;
    }

    internal async Task<AgentFetchResult> FetchAsync(
        string sourceId,
        string id,
        int cursor = 0,
        int maxOutputCharacters = DefaultFetchOutputCharacters,
        string? sourcePath = null,
        CancellationToken cancellationToken = default) {
        if (cursor < 0) throw new AgentUsageException("Fetch cursor must not be negative.");
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        string authorizedPath = _pathPolicy.ResolveInput(string.IsNullOrWhiteSpace(sourcePath)
            ? _registry.GetRegisteredPath(sourceId) : sourcePath);
        AgentSourceRegistration? source = IsIWorkPackage(authorizedPath) ? null
            : _registry.Resolve(sourceId, authorizedPath, cancellationToken);
        (string kind, string value) = AgentOpaqueId.Decode(id);
        AgentFetchResult result;
        if (kind == "mail") {
            if (source == null || !IsEmailStoreSource(source)) {
                throw new AgentUsageException("The mail result id does not belong to an email store.");
            }
            result = FetchEmailStoreItem(source, value, id, cursor, cancellationToken);
        } else {
            if (source != null && IsEmailStoreSource(source)) {
                throw new AgentUsageException("Email-store fetch requires a mail result id.");
            }
            var captured = await ReadDocumentSourceAsync(authorizedPath, source, cancellationToken, sourceId).ConfigureAwait(false);
            result = FetchDocument(captured.Source, captured.Document, kind, value, id, cursor);
        }
        TrimFetch(result, maxOutputCharacters, cursor);
        return result;
    }

    internal AgentCapabilitiesResult Capabilities(
        string? extension = null,
        string operation = "read",
        int maxOutputCharacters = DefaultCapabilitiesOutputCharacters,
        int cursor = 0,
        int conversionCursor = 0) {
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        if (cursor < 0 || cursor > MaximumSearchCursor) {
            throw new AgentUsageException(
                "Capabilities cursor must be between 0 and " + MaximumSearchCursor + ".");
        }
        if (conversionCursor < 0 || conversionCursor > MaximumSearchCursor) {
            throw new AgentUsageException(
                "Capabilities conversion cursor must be between 0 and " + MaximumSearchCursor + ".");
        }
        operation = NormalizeOperation(operation);
        if (operation != "convert" && conversionCursor != 0) {
            throw new AgentUsageException(
                "Capabilities conversion cursor is only valid for the convert operation.");
        }
        string? normalizedExtension = NormalizeExtension(extension);
        OfficeDocumentReader reader = CreateReader();
        var capabilities = reader.Capabilities
            .Where(capability => normalizedExtension == null ||
                capability.Extensions.Contains(normalizedExtension, StringComparer.OrdinalIgnoreCase))
            .Where(capability =>
                operation is "read" or "inspect" or "search" or "fetch" ||
                operation == "convert" &&
                capability.Id != OfficeDocumentReaderBuilderEmailStoreExtensions.HandlerId &&
                capability.Id != OfficeDocumentReaderBuilderEmailExtensions.MailboxHandlerId)
            .OrderBy(capability => capability.Id, StringComparer.Ordinal)
            .Select(capability => new AgentCapabilitySummary {
                Id = capability.Id,
                Name = capability.DisplayName,
                Kind = capability.Kind.ToString(),
                Extensions = capability.Extensions
                    .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
                    .ToArray()
            })
            .ToList();
        OfficeOperationKind? operationKind = GetCatalogOperation(operation);
        var allOperations = operationKind.HasValue
            ? OfficeOperationCapabilityCatalog.All
                .Where(row => row.Operation == operationKind.Value)
                .Where(row => normalizedExtension == null ||
                    row.Extensions.Contains(normalizedExtension, StringComparer.OrdinalIgnoreCase))
                .OrderBy(row => row.Id, StringComparer.Ordinal)
                .Select(row => new AgentOperationCapabilitySummary {
                    Id = row.Id,
                    PackageId = row.PackageId,
                    FormatId = row.FormatId,
                    TargetFormatId = row.TargetFormatId,
                    CapabilityId = row.CapabilityId,
                    Operation = row.Operation.ToString(),
                    State = row.State.ToString(),
                    Extensions = row.Extensions,
                    Api = row.PublicApi,
                    Evidence = row.Evidence,
                    SourceCatalog = row.SourceCatalog,
                    Limitation = row.Limitation
                })
                .ToList()
            : new List<AgentOperationCapabilitySummary>();
        int operationTotal = allOperations.Count;
        var operations = allOperations.Skip(cursor).ToList();
        var allConversions = operation == "convert"
            ? OfficeConversionCapabilityCatalog.AgentRoutes
                .Where(route => normalizedExtension == null ||
                    route.SourceExtensions.Contains(normalizedExtension, StringComparer.OrdinalIgnoreCase))
                .Select(route => new AgentConversionCapabilitySummary {
                    Id = route.Id,
                    Source = route.Source,
                    Target = route.Target,
                    SourceExtensions = route.SourceExtensions,
                    TargetExtension = route.TargetExtension,
                    PackageId = route.PackageId,
                    Api = route.Api,
                    Description = route.Description,
                    Fidelity = route.Fidelity.ToString(),
                    ResultContract = route.ResultContract,
                    BrowserAvailable = route.BrowserAvailable
                })
                .ToList()
            : new List<AgentConversionCapabilitySummary>();
        int conversionTotal = allConversions.Count;
        var conversions = allConversions.Skip(conversionCursor).ToList();
        var result = new AgentCapabilitiesResult {
            Extension = normalizedExtension,
            Operation = operation,
            Returned = capabilities.Count,
            Capabilities = capabilities,
            OperationTotal = operationTotal,
            OperationCursor = cursor,
            OperationNextCursor = cursor + operations.Count < operationTotal
                ? cursor + operations.Count
                : null,
            OperationReturned = operations.Count,
            Operations = operations,
            ConversionTotal = operation == "convert" ? conversionTotal : null,
            ConversionCursor = operation == "convert" ? conversionCursor : null,
            ConversionNextCursor = conversionCursor + conversions.Count < conversionTotal
                ? conversionCursor + conversions.Count
                : null,
            ConversionReturned = conversions.Count,
            Conversions = conversions
        };
        result.Truncated = cursor > 0 || result.OperationNextCursor.HasValue ||
            conversionCursor > 0 || result.ConversionNextCursor.HasValue;
        void ReturnOperations(int count) {
            if (count < operations.Count) operations.RemoveRange(count, operations.Count - count);
            else operations.AddRange(allOperations.Skip(cursor + operations.Count).Take(count - operations.Count));
            result.OperationReturned = count;
            result.OperationNextCursor = cursor + count < operationTotal ? cursor + count : null;
        }
        void ReturnConversions(int count) {
            if (count < conversions.Count) conversions.RemoveRange(count, conversions.Count - count);
            else conversions.AddRange(allConversions.Skip(conversionCursor + conversions.Count).Take(count - conversions.Count));
            result.ConversionReturned = count;
            result.ConversionNextCursor = conversionCursor + count < conversionTotal ? conversionCursor + count : null;
        }
        // Leaves the most rows that fit, or one. Measuring writes the whole result, so rows are not taken off one at a time.
        void ReturnWhatFits(int count, Action<int> returnRows) {
            result.Truncated = true;
            int fits = 1, tooMany = count;
            while (tooMany - fits > 1) {
                int middle = (fits + tooMany) / 2;
                returnRows(middle);
                if (AgentJson.Measure(result) > maxOutputCharacters) tooMany = middle; else fits = middle;
            }
            returnRows(fits);
        }
        while (AgentJson.Measure(result) > maxOutputCharacters &&
               (operations.Count > 0 || conversions.Count > 0 || capabilities.Count > 0)) {
            if (operations.Count > 1) {
                ReturnWhatFits(operations.Count, ReturnOperations);
            } else if (conversions.Count > 1) {
                ReturnWhatFits(conversions.Count, ReturnConversions);
            } else if (normalizedExtension != null &&
                       capabilities.Any(capability => capability.Extensions.Count > 1)) {
                // Keep the matching handler and the pageable operation under a tight budget.
                foreach (AgentCapabilitySummary capability in capabilities) {
                    string matchedExtension = capability.Extensions.First(value =>
                        string.Equals(value, normalizedExtension, StringComparison.OrdinalIgnoreCase));
                    capability.Extensions = new[] { matchedExtension };
                }
            } else if (capabilities.Count > 0) {
                capabilities.RemoveAt(capabilities.Count - 1);
                result.Returned = capabilities.Count;
            } else {
                break;
            }
            result.Truncated = true;
        }
        int measuredCharacters = AgentJson.Measure(result);
        if (measuredCharacters > maxOutputCharacters) {
            throw new AgentUsageException(
                "Capabilities max-output-characters is too small for one operation row. " +
                "Use at least " + measuredCharacters + ".");
        }
        return result;
    }

    private static void RequireDefaultOutputProfile(OfficeConversionProfile profile) {
        if (profile != OfficeConversionProfile.Faithful)
            throw new AgentUsageException("The selected conversion supports the Faithful output profile.");
    }

    internal async Task<AgentConvertResult> ConvertAsync(
        string path,
        string outputPath,
        string? format = null,
        bool overwrite = false,
        CancellationToken cancellationToken = default,
        AgentIWorkOptions? iworkOptions = null,
        long maxInputBytes = 256L * 1024L * 1024L,
        long maxOutputBytes = 512L * 1024L * 1024L,
        OfficeConversionProfile outputProfile = OfficeConversionProfile.Faithful,
        PdfEpubLayout? epubLayout = null, bool ocr = false, string? ocrLanguage = null, string? ocrPages = null,
        EpubReaderProfile? epubProfile = null, bool epubGrayscale = false, string? projectFormat = null, string? projectCurrencyCode = null, string? culture = null) {
        string requested = ResolveConversionFormat(path, outputPath, format);
        System.Globalization.CultureInfo? selectedCulture = null;
        if (culture != null && !ConvertCulture.TryParse(culture, out selectedCulture, out string cultureError)) throw new AgentUsageException(cultureError);
        var generation = projectFormat == null ? null : RouteConvertArguments.ParseProjectFormat(projectFormat);
        if (projectCurrencyCode != null && (requested != "xml" || iworkOptions != null ||
            OfficeConversionCapabilityCatalog.GetSourceExtension(path).ToLowerInvariant() is not (".mpx" or ".mpp" or ".mpt")))
            throw new AgentUsageException("Use projectCurrencyCode for Project XML output from MPX, MPP or MPT.");
        if (projectFormat != null && (generation == null || requested != "mpp" || iworkOptions != null ||
            !string.Equals(OfficeConversionCapabilityCatalog.GetSourceExtension(path), ".xml", StringComparison.OrdinalIgnoreCase)))
            throw new AgentUsageException("Choose mpp14, mpp12, mpp9 or mpp8 for Project XML to MPP conversion.");
        bool useOcr = ocr || ocrLanguage != null || ocrPages != null;
        if ((epubProfile.HasValue || epubGrayscale) && (requested != "epub" || iworkOptions != null))
            throw new AgentUsageException("EPUB reader profiles require EPUB output.");
        // A missing output path is reported by output resolution with the usual usage message.
        if (!string.IsNullOrWhiteSpace(outputPath)) {
            try {
                EpubSaveOptions.ValidateReaderOutputPath(outputPath, epubProfile ?? EpubReaderProfile.Standard, epubGrayscale);
            } catch (ArgumentException error) { throw new AgentUsageException(error.Message); }
        }
        if ((epubLayout.HasValue || useOcr) && (requested != "epub" || iworkOptions is not null ||
            !string.Equals(OfficeConversionCapabilityCatalog.GetSourceExtension(path), ".pdf", StringComparison.OrdinalIgnoreCase)))
            throw new AgentUsageException("EPUB layout and OCR options apply to PDF-to-EPUB conversion.");
        if (epubLayout is { } layout && !Enum.IsDefined(layout))
            throw new AgentUsageException("Choose a supported EPUB layout.");
        if (requested is not ("markdown" or "reader-json")) {
            if (IsIWorkPackage(_pathPolicy.ResolveInput(path)) || iworkOptions is not null) {
                RequireDefaultOutputProfile(outputProfile);
                return await ConvertIWorkAsync(path, outputPath, requested, overwrite, iworkOptions, maxInputBytes,
                    maxOutputBytes, selectedCulture, cancellationToken).ConfigureAwait(false);
            }
            return await ConvertRouteAsync(path, outputPath, requested, overwrite, maxInputBytes,
                maxOutputBytes, outputProfile, cancellationToken, epubLayout, useOcr, ocrLanguage, ocrPages,
                epubProfile, epubGrayscale, generation, projectCurrencyCode, selectedCulture).ConfigureAwait(false);
        }
        RequireDefaultOutputProfile(outputProfile);
        string inputPath = _pathPolicy.ResolveInput(path);
        AgentSourceRegistration? source = IsIWorkPackage(inputPath) ? null : _registry.Register(inputPath, cancellationToken);
        if (source != null && IsEmailStoreSource(source)) {
            throw new AgentUsageException(
                "Whole-store conversion is intentionally disabled. Search the store and fetch selected items.");
        }
        string destination = _pathPolicy.ResolveOutput(outputPath);
        ReaderToolPathSafety.EnsureDistinctFile(inputPath, destination);
        if (Directory.Exists(inputPath)) ReaderToolPathSafety.EnsureOutsideInput(inputPath, destination);
        var publicationGuard = new AgentConversionPublicationGuard(_pathPolicy, inputPath);
        if (!overwrite && File.Exists(destination)) {
            throw new AgentUsageException(
                "Output file already exists. Choose a new path or explicitly enable overwrite.");
        }
        if (source is not null && requested == "markdown" && ConvertRoutes.UsesNotebookMarkdown(inputPath, destination)) {
            AgentConvertResult converted = await ConvertRouteAsync(inputPath, destination, "md", overwrite,
                maxInputBytes, maxOutputBytes, outputProfile, cancellationToken, culture: selectedCulture).ConfigureAwait(false);
            converted.SourceId = source.SourceId;
            converted.Format = "markdown";
            return converted;
        }
        if (selectedCulture != null) throw new AgentUsageException("A culture does not apply to Reader Markdown or JSON output.");
        ReaderToolOutputFormat outputFormat = requested == "reader-json" ? ReaderToolOutputFormat.Json : ReaderToolOutputFormat.Markdown;
        var captured = await ReadDocumentSourceAsync(inputPath, source, cancellationToken, useIngestionProfile: false).ConfigureAwait(false);
        source = captured.Source;
        OfficeDocumentReadResult document = captured.Document;
        string content = ReaderToolOutput.FormatDocument(document, outputFormat);
        var fingerprint = ReaderToolOutput.FingerprintText(content, cancellationToken);
        await ReaderToolOutput.WriteFileAsync(
            destination,
            content,
            overwrite,
            cancellationToken,
            async token => {
                if (!await publicationGuard.CanPublishAsync(destination, isDirectory: false, token).ConfigureAwait(false))
                    throw new UnauthorizedAccessException("The source or output permission changed before publication.");
            }).ConfigureAwait(false);
        return new AgentConvertResult {
            SourceId = source.SourceId,
            SourcePath = source.Path,
            OutputPath = destination,
            Format = requested,
            LengthBytes = fingerprint.LengthBytes,
            Sha256 = fingerprint.Sha256,
            DiagnosticCount = document.Diagnostics.Count
        };
    }

    private static OfficeDocumentReader CreateReader(bool useIngestionProfile = true) {
        var email = new ReaderEmailHandlersOptions {
            Artifacts = new ReaderEmailOptions {
                ConcealedTextPolicy = EmailConcealedTextPolicy.ExcludeRemovable
            },
            Stores = new ReaderEmailStoreOptions {
                ConcealedTextPolicy = EmailConcealedTextPolicy.ExcludeRemovable,
                ItemReadOptions = new EmailStoreItemReadOptions {
                    Parts = AgentEmailParts,
                    PreferStreamingAttachmentContent = true
                },
                MaxItems = MaximumSearchResults,
                StreamAttachmentContent = true,
                ComputeSourceHash = false
            }
        };
        return new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers(new ReaderAllOptions {
                Email = email,
                Pdf = useIngestionProfile ? ReaderPdfOptions.CreateIngestionProfile() : null
            })
            .Build();
    }

    private async Task<OfficeDocumentReadResult> ReadDocumentAsync(
        string path,
        CancellationToken cancellationToken,
        bool computeHashes = false,
        long maxInputBytes = ReaderToolArguments.DefaultMaxInputBytes,
        bool useIngestionProfile = true) {
        OfficeDocumentReader reader = CreateReader(useIngestionProfile);
        ReaderOptions options = useIngestionProfile ? ReaderOptions.CreateSafeIngestion() : new ReaderOptions();
        options.MaxInputBytes = maxInputBytes;
        options.MaxChars = DefaultFetchOutputCharacters;
        options.ComputeHashes = computeHashes;
        options.OpenFile = _pathPolicy.OpenSharedFile;
        return await reader.ReadDocumentAsync(path, options, cancellationToken).ConfigureAwait(false);
    }

    private static bool IsEmailStoreSource(AgentSourceRegistration source) {
        if (source.IsDirectory) return !AgentSourceRegistry.IsIWorkPackagePath(source.Path);
        string extension = Path.GetExtension(source.Path);
        return extension.Equals(".pst", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".ost", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".olm", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".dbx", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".emlx", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".nsf", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".mbox", StringComparison.OrdinalIgnoreCase) ||
               extension.Equals(".mbx", StringComparison.OrdinalIgnoreCase);
    }

    private static int ValidateOutputBudget(int value) {
        if (value < MinimumOutputCharacters || value > MaximumOutputCharacters) {
            throw new AgentUsageException(
                "Maximum output characters must be between " +
                MinimumOutputCharacters + " and " + MaximumOutputCharacters + ".");
        }
        return value;
    }

    private static void ValidateSearchBounds(int take, int cursor) {
        if (take < 1 || take > MaximumSearchResults) {
            throw new AgentUsageException(
                "Search take must be between 1 and " + MaximumSearchResults + ".");
        }
        if (cursor < 0 || cursor > MaximumSearchCursor) {
            throw new AgentUsageException(
                "Search cursor must be between 0 and " + MaximumSearchCursor + ".");
        }
    }

    private static string NormalizeOperation(string operation) {
        string normalized = string.IsNullOrWhiteSpace(operation)
            ? "read"
            : operation.Trim().ToLowerInvariant();
        return normalized switch {
            "create" or "read" or "edit" or "preserve" or "inspect" or "validate" or "remove" or
                "search" or "fetch" or "convert" or "export" => normalized,
            _ => throw new AgentUsageException(
                "Capability operation must be create, read, edit, preserve, inspect, validate, remove, search, fetch, convert, or export.")
        };
    }

    private static OfficeOperationKind? GetCatalogOperation(string operation) => operation switch {
        "create" => OfficeOperationKind.Create,
        "read" => OfficeOperationKind.Read,
        "edit" => OfficeOperationKind.Edit,
        "preserve" => OfficeOperationKind.Preserve,
        "inspect" => OfficeOperationKind.Inspect,
        "validate" => OfficeOperationKind.Validate,
        "remove" => OfficeOperationKind.Remove,
        "convert" => OfficeOperationKind.Convert,
        "export" => OfficeOperationKind.Export,
        _ => null
    };

    private static string? NormalizeExtension(string? extension) {
        if (string.IsNullOrWhiteSpace(extension)) return null;
        string value = extension.Trim();
        string normalized = value.StartsWith(".", StringComparison.Ordinal) ? value : "." + value;
        if (normalized.Length > 64) {
            throw new AgentUsageException("Capability extensions must not exceed 64 characters.");
        }
        return normalized;
    }
}
