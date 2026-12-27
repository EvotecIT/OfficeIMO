using System.Security.Cryptography;
using OfficeIMO.Internal;

namespace OfficeIMO.Html;

/// <summary>
/// Operation-scoped owner for HTML resource policy, resolution, MIME validation, deduplication,
/// caching, budgets, timeouts, cancellation evidence, canonical identities, and content digests.
/// </summary>
public sealed partial class HtmlResourceSession {
    private int _resolverRequestCount;
    private readonly object _diagnosticSync = new object();
    private readonly Dictionary<string, HtmlResolvedResource> _resources = new Dictionary<string, HtmlResolvedResource>(HtmlResourceIdentityComparer.Instance);
    private readonly Dictionary<string, string> _resolvedSources = new Dictionary<string, string>(HtmlResourceIdentityComparer.Instance);
    private readonly HashSet<string> _attempted = new HashSet<string>(HtmlResourceIdentityComparer.Instance);
    private readonly HashSet<string> _budgetedStylesheets = new HashSet<string>(HtmlResourceIdentityComparer.Instance);
    private readonly HashSet<string> _rejectedStylesheets = new HashSet<string>(HtmlResourceIdentityComparer.Instance);
    private readonly Dictionary<string, List<int>> _missingCssImageDiagnostics = new Dictionary<string, List<int>>(HtmlResourceIdentityComparer.Instance);
    private readonly List<HtmlResourceSessionEntry> _entries = new List<HtmlResourceSessionEntry>();
    private readonly IReadOnlyList<HtmlResourceSessionEntry> _readOnlyEntries;

    /// <summary>Creates an independent resource session.</summary>
    public HtmlResourceSession(
        HtmlUrlPolicy? resourcePolicy = null,
        HtmlRenderResourceResolver? resolver = null,
        TimeSpan? resourceTimeout = null,
        int maxConcurrentLoads = 8,
        long maxResourceBytes = 10L * 1024L * 1024L,
        long maxTotalResourceBytes = 50L * 1024L * 1024L,
        int maxResourceCount = 256,
        int maxResourceRequests = 512,
        int maxStylesheetImportDepth = 16) {
        ResourcePolicy = (resourcePolicy ?? HtmlUrlPolicy.CreateOfficeIMOProfile()).Clone();
        Resolver = resolver;
        ResourceTimeout = resourceTimeout ?? TimeSpan.FromSeconds(30D);
        MaxConcurrentLoads = maxConcurrentLoads;
        MaxResourceBytes = maxResourceBytes;
        MaxTotalResourceBytes = maxTotalResourceBytes;
        MaxResourceCount = maxResourceCount;
        MaxResourceRequests = maxResourceRequests;
        MaxStylesheetImportDepth = maxStylesheetImportDepth;
        ValidateLimits();
        Diagnostics = new HtmlDiagnosticReport();
        _readOnlyEntries = _entries.AsReadOnly();
    }

    internal HtmlResourceSession(HtmlRenderOptions options, HtmlDiagnosticReport diagnostics) {
        ArgumentNullException.ThrowIfNull(options);
        ResourcePolicy = options.GetResourceUrlPolicy().Clone();
        Resolver = options.ResourceResolver;
        SynchronousResolver = options.SynchronousResourceResolver;
        ResourceTimeout = options.ResourceTimeout;
        MaxConcurrentLoads = options.MaxConcurrentResourceLoads;
        MaxResourceBytes = options.MaxResourceBytes;
        MaxTotalResourceBytes = options.MaxTotalResourceBytes;
        MaxResourceCount = options.MaxResourceCount;
        MaxResourceRequests = options.MaxResourceRequests;
        MaxStylesheetImportDepth = options.MaxStylesheetImportDepth;
        ValidateLimits();
        Diagnostics = diagnostics ?? throw new ArgumentNullException(nameof(diagnostics));
        _readOnlyEntries = _entries.AsReadOnly();
    }

    /// <summary>Resource URL policy snapshot owned by this operation.</summary>
    public HtmlUrlPolicy ResourcePolicy { get; }

    /// <summary>Asynchronous application resolver snapshot owned by this operation.</summary>
    public HtmlRenderResourceResolver? Resolver { get; }

    /// <summary>Deadline after which one resolver invocation's cancellation token is cancelled.</summary>
    /// <remarks>Cancellation is cooperative. The session waits for the resolver to return, and rejects content returned after the deadline.</remarks>
    public TimeSpan ResourceTimeout { get; }

    /// <summary>Maximum concurrent asynchronous resolver invocations.</summary>
    public int MaxConcurrentLoads { get; }

    /// <summary>Maximum accepted bytes for one resource.</summary>
    public long MaxResourceBytes { get; }

    /// <summary>Maximum accepted bytes for the operation.</summary>
    public long MaxTotalResourceBytes { get; }

    /// <summary>Maximum accepted resource count.</summary>
    public int MaxResourceCount { get; }

    /// <summary>Maximum attempted resolver requests.</summary>
    public int MaxResourceRequests { get; }

    /// <summary>Maximum external stylesheet import depth.</summary>
    public int MaxStylesheetImportDepth { get; }

    /// <summary>Diagnostics emitted by this session.</summary>
    public HtmlDiagnosticReport Diagnostics { get; }

    /// <summary>Accepted canonical resources in acceptance order.</summary>
    public IReadOnlyList<HtmlResourceSessionEntry> Resources => _readOnlyEntries;

    internal HtmlRenderSynchronousResourceResolver? SynchronousResolver { get; }

    /// <summary>Total accepted encoded bytes.</summary>
    public long AcceptedResourceBytes { get; private set; }

    /// <summary>Number of accepted deduplicated resources.</summary>
    public int AcceptedResourceCount { get; private set; }

    /// <summary>Number of resolver requests reserved by the session.</summary>
    public int ResolverRequestCount => Volatile.Read(ref _resolverRequestCount);

    /// <summary>Resolves a manifest synchronously using the configured synchronous package resolver, when present.</summary>
    public static HtmlResourceSession Resolve(
        HtmlResourceManifest manifest,
        HtmlRenderOptions options,
        HtmlDiagnosticReport? diagnostics = null,
        CancellationToken cancellationToken = default) =>
        HtmlRenderResourceLoader.Load(
            manifest,
            options,
            diagnostics ?? new HtmlDiagnosticReport(),
            HtmlConversionLimits.UntrustedDefaults,
            cancellationToken);

    /// <summary>Resolves a manifest asynchronously using one operation-scoped session.</summary>
    public static Task<HtmlResourceSession> ResolveAsync(
        HtmlResourceManifest manifest,
        HtmlRenderOptions options,
        HtmlDiagnosticReport? diagnostics = null,
        CancellationToken cancellationToken = default) =>
        HtmlRenderResourceLoader.LoadAsync(
            manifest,
            options,
            diagnostics ?? new HtmlDiagnosticReport(),
            HtmlConversionLimits.UntrustedDefaults,
            cancellationToken);

    internal void MarkAttempted(HtmlResourceReference reference) {
        if (reference.Source.Length > 0) _attempted.Add(reference.Source);
        if (reference.ResolvedSource.Length > 0) _attempted.Add(reference.ResolvedSource);
    }

    internal void RecordMissingCssImage(HtmlResourceReference reference) {
        if (reference.Kind != HtmlResourceKind.Image
            || !(reference.AttributeName.StartsWith("css-", StringComparison.Ordinal)
                || reference.AttributeName.StartsWith("style-", StringComparison.Ordinal))) return;
        int index = Diagnostics.Count - 1;
        AddMissingCssImageAlias(reference.ResolvedSource, index);
    }

    private void AddMissingCssImageAlias(string source, int index) {
        if (source.Length == 0) return;
        if (!_missingCssImageDiagnostics.TryGetValue(source, out List<int>? indices)) {
            indices = new List<int>();
            _missingCssImageDiagnostics.Add(source, indices);
        }
        indices.Add(index);
    }

    internal void DeferMissingCssImageLoss(int firstDiagnostic = 0) {
        foreach (int index in _missingCssImageDiagnostics.Values.SelectMany(static indices => indices).Distinct().Where(index => index >= firstDiagnostic)) {
            HtmlDiagnostic diagnostic = Diagnostics[index];
            Diagnostics.Replace(index, diagnostic.WithImpact(OfficeDiagnosticSeverity.Information, OfficeConversionLossKind.None));
        }
    }

    internal void MarkImageUsed(string? resolvedSource) {
        PromoteMissingCssImage(resolvedSource);
    }

    private void PromoteMissingCssImage(string? source) {
        if (string.IsNullOrWhiteSpace(source)
            || !_missingCssImageDiagnostics.TryGetValue(source!, out List<int>? indices)) return;
        foreach (int index in indices) {
            HtmlDiagnostic diagnostic = Diagnostics[index];
            if (diagnostic.Severity == OfficeDiagnosticSeverity.Information) {
                Diagnostics.Replace(index, diagnostic.WithImpact(OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission));
            }
        }
    }

    internal void Add(HtmlResourceReference reference, HtmlResolvedResource resource, Uri? requestUri = null) {
        AcceptedResourceBytes += resource.Length;
        AcceptedResourceCount++;
        string canonicalSource = GetCanonicalSource(reference, resource, requestUri);
        AddAliases(reference, canonicalSource, resource, requestUri);
        _entries.Add(CreateEntry(reference.Kind, reference.Source, canonicalSource, resource));
    }

    private void AddAliases(
        HtmlResourceReference reference,
        string canonicalSource,
        HtmlResolvedResource resource,
        Uri? requestUri = null) {
        if (reference.Source.Length > 0) {
            _resources[reference.Source] = resource;
            _resolvedSources[reference.Source] = canonicalSource;
        }

        if (reference.ResolvedSource.Length > 0) {
            _resources[reference.ResolvedSource] = resource;
            _resolvedSources[reference.ResolvedSource] = canonicalSource;
        }
        if (canonicalSource.Length > 0) {
            _resources[canonicalSource] = resource;
            _resolvedSources[canonicalSource] = canonicalSource;
        }
        if (requestUri != null) {
            _resources[requestUri.AbsoluteUri] = resource;
            _resolvedSources[requestUri.AbsoluteUri] = canonicalSource;
        }
    }

    private static string GetCanonicalSource(HtmlResourceReference reference, HtmlResolvedResource resource, Uri? requestUri = null) =>
        resource.FinalUri?.IsAbsoluteUri == true
            ? resource.FinalUri.AbsoluteUri
            : requestUri?.AbsoluteUri ?? reference.ResolvedSource;

    internal bool TryReserveRequest(HtmlResourceReference reference) {
        while (true) {
            int current = Volatile.Read(ref _resolverRequestCount);
            if (current >= MaxResourceRequests) break;
            if (Interlocked.CompareExchange(ref _resolverRequestCount, current + 1, current) == current) return true;
        }

        lock (_diagnosticSync) {
            Diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.ResourceRequestLimitExceeded,
                "Resource resolver invocations exceeded the configured operation-wide request limit.",
                OfficeDiagnosticSeverity.Error, reference.Source, "limit=" + MaxResourceRequests,
                OfficeConversionLossKind.Omission);
        }
        return false;
    }

    internal bool TryAccept(
        HtmlResourceReference reference,
        HtmlResolvedResource resource,
        out bool stop,
        out bool alreadyAccepted,
        Uri? requestUri = null) {
        stop = false;
        alreadyAccepted = false;
        string canonicalSource = GetCanonicalSource(reference, resource, requestUri);
        if (canonicalSource.Length > 0 && _resources.TryGetValue(canonicalSource, out HtmlResolvedResource? accepted)) {
            if (!IsAcceptedContentType(reference.Kind, accepted.ContentType)) {
                Diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.ResourceContentTypeRejected,
                    "A resolver returned a canonical resource incompatible with the requested resource kind.",
                    OfficeDiagnosticSeverity.Warning, reference.Source,
                    reference.Kind + ":" + accepted.ContentType, OfficeConversionLossKind.Omission);
                return false;
            }
            AddAliases(reference, canonicalSource, accepted, requestUri);
            if (reference.Kind == HtmlResourceKind.Stylesheet) {
                PropagateStylesheetState(_budgetedStylesheets, reference, canonicalSource);
                PropagateStylesheetState(_rejectedStylesheets, reference, canonicalSource);
            }
            alreadyAccepted = true;
            return true;
        }
        long length = resource.Length;
        if (length > MaxResourceBytes) {
            Diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded,
                "A resolved resource exceeded the configured per-resource byte limit.",
                OfficeDiagnosticSeverity.Warning, reference.Source, "bytes=" + length,
                OfficeConversionLossKind.Omission);
            return false;
        }
        if (AcceptedResourceCount >= MaxResourceCount) {
            Diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.ResourceCountLimitExceeded,
                "Resolved resources exceeded the configured operation-wide count limit.",
                OfficeDiagnosticSeverity.Error, reference.Source, "limit=" + MaxResourceCount,
                OfficeConversionLossKind.Omission);
            stop = true;
            return false;
        }
        if (length > MaxTotalResourceBytes - AcceptedResourceBytes - DecodedFontBytes) {
            Diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded,
                "Resolved resources exceeded the configured total byte limit.",
                OfficeDiagnosticSeverity.Error, reference.Source,
                "bytes=" + (AcceptedResourceBytes + DecodedFontBytes + length), OfficeConversionLossKind.Omission);
            stop = true;
            return false;
        }
        if (!IsAcceptedContentType(reference.Kind, resource.ContentType)) {
            Diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.ResourceContentTypeRejected,
                "A resolver returned an incompatible media type for the requested resource kind.",
                OfficeDiagnosticSeverity.Warning, reference.Source,
                reference.Kind + ":" + resource.ContentType, OfficeConversionLossKind.Omission);
            return false;
        }

        Add(reference, resource, requestUri);
        return true;
    }

    internal bool CanAcceptInlineResource(
        long estimatedBytes,
        out string diagnosticCode,
        out string diagnosticDetail) {
        if (estimatedBytes > MaxResourceBytes) {
            diagnosticCode = HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded;
            diagnosticDetail = "bytes=" + estimatedBytes;
            return false;
        }

        if (AcceptedResourceCount >= MaxResourceCount) {
            diagnosticCode = HtmlRenderDiagnosticCodes.ResourceCountLimitExceeded;
            diagnosticDetail = "limit=" + MaxResourceCount;
            return false;
        }

        if (estimatedBytes > MaxTotalResourceBytes - AcceptedResourceBytes - DecodedFontBytes) {
            diagnosticCode = HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded;
            diagnosticDetail = "bytes=" + (AcceptedResourceBytes + DecodedFontBytes + estimatedBytes);
            return false;
        }

        diagnosticCode = string.Empty;
        diagnosticDetail = string.Empty;
        return true;
    }

    internal bool TryAcceptInline(
        HtmlResourceKind kind,
        string resolvedSource,
        HtmlResolvedResource resource,
        out string diagnosticCode,
        out string diagnosticDetail) {
        ArgumentException.ThrowIfNullOrWhiteSpace(resolvedSource);
        ArgumentNullException.ThrowIfNull(resource);
        if (_resources.ContainsKey(resolvedSource)) {
            diagnosticCode = string.Empty;
            diagnosticDetail = string.Empty;
            return true;
        }
        if (!IsAcceptedContentType(kind, resource.ContentType)) {
            diagnosticCode = HtmlRenderDiagnosticCodes.ResourceContentTypeRejected;
            diagnosticDetail = kind + ":" + resource.ContentType;
            return false;
        }
        if (!CanAcceptInlineResource(resource.Length, out diagnosticCode, out diagnosticDetail)) return false;
        AcceptedResourceBytes += resource.Length;
        AcceptedResourceCount++;
        _resources[resolvedSource] = resource;
        _resolvedSources[resolvedSource] = resolvedSource;
        _entries.Add(CreateEntry(kind, resolvedSource, resolvedSource, resource));
        diagnosticCode = string.Empty;
        diagnosticDetail = string.Empty;
        return true;
    }

    /// <summary>Gets a cached resource by original or canonical source.</summary>
    public bool TryGet(string? source, string? resolvedSource, out HtmlResolvedResource resource) {
        if (!string.IsNullOrWhiteSpace(resolvedSource) && _resources.TryGetValue(resolvedSource!, out resource!)) return true;
        if (!string.IsNullOrWhiteSpace(source) && _resources.TryGetValue(source!, out resource!)) return true;
        resource = null!;
        return false;
    }

    internal bool TryGetResolvedSource(string? source, string? resolvedSource, out string value) {
        if (!string.IsNullOrWhiteSpace(resolvedSource) && _resolvedSources.TryGetValue(resolvedSource!, out value!)) return true;
        if (!string.IsNullOrWhiteSpace(source) && _resolvedSources.TryGetValue(source!, out value!)) return true;
        value = string.Empty;
        return false;
    }

    internal bool WasAttempted(string? source, string? resolvedSource) =>
        !string.IsNullOrWhiteSpace(source) && _attempted.Contains(source!)
        || !string.IsNullOrWhiteSpace(resolvedSource) && _attempted.Contains(resolvedSource!);

    internal void MarkStylesheetBudgeted(HtmlResourceReference reference) =>
        MarkStylesheetState(_budgetedStylesheets, reference);

    internal void MarkStylesheetRejected(HtmlResourceReference reference) =>
        MarkStylesheetState(_rejectedStylesheets, reference);

    internal bool WasStylesheetBudgeted(string? source, string? resolvedSource) =>
        ContainsStylesheetState(_budgetedStylesheets, source, resolvedSource);

    internal bool WasStylesheetRejected(string? source, string? resolvedSource) =>
        ContainsStylesheetState(_rejectedStylesheets, source, resolvedSource);

    private void MarkStylesheetState(HashSet<string> state, HtmlResourceReference reference) {
        if (reference.Source.Length > 0) state.Add(reference.Source);
        if (reference.ResolvedSource.Length > 0) state.Add(reference.ResolvedSource);
        if (TryGetResolvedSource(reference.Source, reference.ResolvedSource, out string canonicalSource)
            && canonicalSource.Length > 0) {
            state.Add(canonicalSource);
        }
    }

    private void PropagateStylesheetState(
        HashSet<string> state,
        HtmlResourceReference reference,
        string canonicalSource) {
        if (canonicalSource.Length > 0 && state.Contains(canonicalSource)) {
            MarkStylesheetState(state, reference);
        }
    }

    private static bool ContainsStylesheetState(HashSet<string> state, string? source, string? resolvedSource) =>
        !string.IsNullOrWhiteSpace(source) && state.Contains(source!)
        || !string.IsNullOrWhiteSpace(resolvedSource) && state.Contains(resolvedSource!);

    private static HtmlResourceSessionEntry CreateEntry(
        HtmlResourceKind kind,
        string source,
        string canonicalSource,
        HtmlResolvedResource resource) =>
        new(kind, source, canonicalSource, resource);

    private void ValidateLimits() {
        if (ResourceTimeout <= TimeSpan.Zero || ResourceTimeout == Timeout.InfiniteTimeSpan) throw new ArgumentOutOfRangeException(nameof(ResourceTimeout));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxConcurrentLoads);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxResourceBytes);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxTotalResourceBytes, MaxResourceBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxResourceCount);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxResourceRequests, MaxResourceCount);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxStylesheetImportDepth);
    }

    internal static bool IsAcceptedContentType(HtmlResourceKind kind, string contentType) {
        string normalized = contentType.Split(';')[0].Trim();
        if (kind == HtmlResourceKind.Image) return normalized.StartsWith("image/", StringComparison.OrdinalIgnoreCase);
        if (kind == HtmlResourceKind.Media) return normalized.StartsWith("audio/", StringComparison.OrdinalIgnoreCase) ||
            normalized.StartsWith("video/", StringComparison.OrdinalIgnoreCase) || string.Equals(normalized, "text/vtt", StringComparison.OrdinalIgnoreCase);
        if (kind == HtmlResourceKind.Font) {
            return normalized.StartsWith("font/", StringComparison.OrdinalIgnoreCase)
                || normalized.StartsWith("application/font-", StringComparison.OrdinalIgnoreCase)
                || normalized.StartsWith("application/x-font-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalized, "application/octet-stream", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalized, "binary/octet-stream", StringComparison.OrdinalIgnoreCase);
        }
        return kind == HtmlResourceKind.Stylesheet
            && (string.Equals(normalized, "text/css", StringComparison.OrdinalIgnoreCase)
                || string.Equals(normalized, "application/css", StringComparison.OrdinalIgnoreCase));
    }
}

/// <summary>Immutable accepted-resource identity and evidence.</summary>
public sealed class HtmlResourceSessionEntry {
    private readonly HtmlResolvedResource _resource;
    private string? _sha256;

    internal HtmlResourceSessionEntry(HtmlResourceKind kind, string source, string canonicalSource,
        HtmlResolvedResource resource) {
        Kind = kind;
        Source = source;
        CanonicalSource = canonicalSource;
        ContentType = resource.ContentType;
        Length = resource.Length;
        _resource = resource;
    }

    /// <summary>Resource kind requested by the document.</summary>
    public HtmlResourceKind Kind { get; }
    /// <summary>Original policy-approved source.</summary>
    public string Source { get; }
    /// <summary>Canonical absolute URI or data source used as the cache identity.</summary>
    public string CanonicalSource { get; }
    /// <summary>Validated MIME type.</summary>
    public string ContentType { get; }
    /// <summary>Accepted encoded byte length.</summary>
    public long Length { get; }
    /// <summary>Lower-case SHA-256 content digest.</summary>
    /// <remarks>Computed from the accepted snapshot when first read; rendering itself does not need it.</remarks>
    public string Sha256 => _sha256 ??= ComputeSha256(_resource.EncodedBytes);

    private static string ComputeSha256(byte[] bytes) {
        byte[] digest;
        using (SHA256 sha = SHA256.Create()) digest = sha.ComputeHash(bytes);
        return OfficeRuntimeCompatibility.ToLowerHexString(digest);
    }
}

internal static partial class HtmlRenderResourceLoader {
    private const string ComponentName = "OfficeIMO.Html.Renderer";

    private readonly struct ResourceResolution {
        internal ResourceResolution(bool isHandled, HtmlResolvedResource? resource) {
            IsHandled = isHandled;
            Resource = resource;
        }

        internal bool IsHandled { get; }
        internal HtmlResolvedResource? Resource { get; }
    }

    private delegate Task<ResourceResolution> ResourceResolver(
        HtmlRenderResourceRequest request,
        CancellationToken cancellationToken);

    private readonly struct PendingResource {
        internal PendingResource(HtmlResourceReference reference, int importDepth) {
            Reference = reference;
            ImportDepth = importDepth;
        }

        internal HtmlResourceReference Reference { get; }
        internal int ImportDepth { get; }
    }

    private readonly struct CompletedResolution {
        internal CompletedResolution(PendingResource pending, Uri uri, ResourceResolution resolution, Exception? exception) {
            Pending = pending;
            Uri = uri;
            Resolution = resolution;
            Exception = exception;
        }

        internal PendingResource Pending { get; }
        internal Uri Uri { get; }
        internal ResourceResolution Resolution { get; }
        internal Exception? Exception { get; }
    }

    internal static HtmlResourceSession Load(
        HtmlResourceManifest manifest,
        HtmlRenderOptions options,
        HtmlDiagnosticReport diagnostics,
        HtmlConversionLimits limits,
        CancellationToken cancellationToken,
        HtmlCssByteBudget? cssBudget = null,
        HtmlResourceSession? existingSession = null,
        bool deferPageMarginBackgrounds = false) {
        var session = existingSession ?? new HtmlResourceSession(options, diagnostics);
        HtmlRenderSynchronousResourceResolver? resolver = session.SynchronousResolver;
        if (resolver == null) return session;
        return LoadCoreAsync(
                manifest,
                options,
                session,
                limits,
                cancellationToken,
                cssBudget,
                markAttemptedBeforeResolve: false,
                deferPageMarginBackgrounds: deferPageMarginBackgrounds,
                resolver: (request, token) => {
                    bool isHandled = resolver(
                        request,
                        token,
                        out HtmlResolvedResource? resource);
                    return Task.FromResult(
                        new ResourceResolution(isHandled, resource));
                })
            .GetAwaiter()
            .GetResult();
    }

    internal static Task<HtmlResourceSession> LoadAsync(
        HtmlResourceManifest manifest,
        HtmlRenderOptions options,
        HtmlDiagnosticReport diagnostics,
        HtmlConversionLimits limits,
        CancellationToken cancellationToken,
        HtmlCssByteBudget? cssBudget = null,
        HtmlResourceSession? existingSession = null,
        bool deferPageMarginBackgrounds = false) {
        var session = existingSession ?? new HtmlResourceSession(options, diagnostics);
        HtmlRenderResourceResolver? resolver = session.Resolver;
        if (resolver == null) {
            return Task.FromResult(session);
        }
        return LoadCoreAsync(
            manifest,
            options,
            session,
            limits,
            cancellationToken,
            cssBudget,
            markAttemptedBeforeResolve: true,
            deferPageMarginBackgrounds: deferPageMarginBackgrounds,
            resolver: async (request, token) => new ResourceResolution(
                true,
                await resolver(request, token).ConfigureAwait(false)));
    }

    internal static Task<HtmlResourceSession> LoadArchiveAsync(HtmlResourceManifest manifest, HtmlRenderOptions options,
        HtmlDiagnosticReport diagnostics, HtmlConversionLimits limits, CancellationToken cancellationToken) {
        var session = new HtmlResourceSession(options, diagnostics);
        return LoadCoreAsync(manifest, options, session, limits, cancellationToken, cssBudget: new HtmlCssByteBudget(limits),
            markAttemptedBeforeResolve: true, archiveResources: true, resolver: async (request, token) => {
                token.ThrowIfCancellationRequested();
                // Fragments select a view of the fetched resource, not bytes in its payload.
                // Keep the original URI on the reference for subsequent rewriting.
                if (HtmlDataUri.TryParse(request.Uri.GetLeftPart(UriPartial.Query), out HtmlDataUri data)) {
                    if (data.EstimateDecodedByteCount() > session.MaxResourceBytes)
                        throw new HtmlRenderResourceByteLimitException(data.EstimateDecodedByteCount());
                    if (data.EstimateDecodedByteCount() > session.MaxTotalResourceBytes - session.AcceptedResourceBytes)
                        throw new HtmlRenderTotalResourceByteLimitException(data.EstimateDecodedByteCount());
                    return new ResourceResolution(true, new HtmlResolvedResource(data.DecodeBytes(), data.MediaType));
                }
                return new ResourceResolution(true, session.Resolver == null ? null : await session.Resolver(request, token).ConfigureAwait(false));
            });
    }

    private static async Task<HtmlResourceSession> LoadCoreAsync(
        HtmlResourceManifest manifest,
        HtmlRenderOptions options,
        HtmlResourceSession result,
        HtmlConversionLimits limits,
        CancellationToken cancellationToken,
        HtmlCssByteBudget? cssBudget,
        bool markAttemptedBeforeResolve,
        ResourceResolver resolver,
        bool archiveResources = false,
        bool deferPageMarginBackgrounds = false) {
        HtmlDiagnosticReport diagnostics = result.Diagnostics;
        HtmlUrlPolicy resourcePolicy = HtmlResourceUrlPolicy.Create(result.ResourcePolicy);
        var requestAliases = new Dictionary<string, List<HtmlResourceReference>>(HtmlResourceSeenKeyComparer.Instance);
        var pending = new Queue<PendingResource>();
        foreach (HtmlResourceReference reference in manifest.Resources) {
            result.RegisterImagePlan(reference);
            pending.Enqueue(new PendingResource(reference, 0));
        }

        var resourceOptions = new HtmlResourcePipelineOptions {
            ResourceUrlPolicy = result.ResourcePolicy.Clone(),
            Limits = limits.Clone(),
            MaxResponsiveImageCandidates = options.ResponsiveImageCandidateLimit,
            MaxResponsiveImageSizesCharacters = options.ResponsiveImageSizesCharacterLimit,
            MediaContext = options.MediaContext,
            MediaWidth = options.CssMediaWidth,
            MediaHeight = options.CssMediaHeight,
            DevicePixelRatio = options.MediaFeatures.ResolutionDpi / HtmlRenderOptions.CssPixelsPerInch,
            DefaultFontSize = options.DefaultFontSize,
            MediaFeatures = options.MediaFeatures.Clone(),
            DeferPageMarginBackgrounds = deferPageMarginBackgrounds
        };
        bool stop = false;
        int concurrency = markAttemptedBeforeResolve ? result.MaxConcurrentLoads : 1;
        while (pending.Count > 0 && !stop) {
            cancellationToken.ThrowIfCancellationRequested();
            // At capacity, drain duplicates and non-loadable references before rejecting a new dependency.
            int batchCapacity = Math.Max(1, Math.Min(concurrency, result.MaxResourceCount - result.AcceptedResourceCount));
            var tasks = new List<Task<CompletedResolution>>(batchCapacity);
            while (tasks.Count < batchCapacity && pending.Count > 0) {
                PendingResource pendingResource = pending.Dequeue();
                HtmlResourceReference reference = pendingResource.Reference;
                if (!reference.IsAllowed || !(IsLoadableKind(reference.Kind) || archiveResources && reference.Kind == HtmlResourceKind.Media) || reference.ResolvedSource.Length == 0) continue;
                if (!archiveResources && reference.ResolvedSource.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) continue;
                if (!Uri.TryCreate(reference.ResolvedSource, UriKind.Absolute, out _)) {
                    diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ResourceUriInvalid, "A policy-approved resource could not be represented as an absolute URI.", OfficeDiagnosticSeverity.Warning, reference.Source, reference.ResolvedSource, OfficeConversionLossKind.Omission);
                    continue;
                }
                if (!TryAuthorizeResourceRequest(reference, resourcePolicy, diagnostics, out Uri uri)) continue;
                if (!archiveResources && uri.Scheme.Equals("data", StringComparison.OrdinalIgnoreCase)) continue;
                string requestKey = GetSeenKey(reference.Kind, uri.AbsoluteUri);
                if (!result.TryAddRequestIdentity(requestKey)) {
                    if (requestAliases.TryGetValue(requestKey, out List<HtmlResourceReference>? aliases)) aliases.Add(reference);
                    result.AliasAcceptedRequest(reference, uri);
                    if (markAttemptedBeforeResolve) result.MarkAttempted(reference);
                    continue;
                }
                requestAliases.Add(requestKey, new List<HtmlResourceReference> { reference });
                if (result.AcceptedResourceCount >= result.MaxResourceCount) {
                    diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ResourceCountLimitExceeded, "Resolved resources exceeded the configured operation-wide count limit.", OfficeDiagnosticSeverity.Error, reference.Source, "limit=" + result.MaxResourceCount, OfficeConversionLossKind.Omission);
                    stop = true;
                    break;
                }
                if (!result.TryReserveRequest(reference)) {
                    stop = true;
                    break;
                }

                if (markAttemptedBeforeResolve) {
                    result.MarkAttempted(reference);
                }

                tasks.Add(ResolvePendingAsync(pendingResource, uri, result.ResourceTimeout, resolver,
                    () => result.TryReserveRequest(reference), cancellationToken));
            }

            if (tasks.Count == 0) continue;
            CompletedResolution[] completed = await Task.WhenAll(tasks).ConfigureAwait(false);
            foreach (CompletedResolution item in completed) {
                cancellationToken.ThrowIfCancellationRequested();
                PendingResource pendingResource = item.Pending;
                HtmlResourceReference reference = pendingResource.Reference;
                if (item.Exception != null) {
                    if (item.Exception is HtmlRenderTotalResourceByteLimitException totalByteLimit) {
                        result.MarkAttempted(reference);
                        diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded, "Resolved resources exceeded the configured total byte limit.", OfficeDiagnosticSeverity.Error, reference.Source, "bytes=" + totalByteLimit.ActualBytes, OfficeConversionLossKind.Omission);
                        stop = true;
                        break;
                    } else if (item.Exception is HtmlRenderResourceByteLimitException byteLimit) {
                        result.MarkAttempted(reference);
                        diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded, "A resolved resource exceeded the configured per-resource byte limit.", OfficeDiagnosticSeverity.Warning, reference.Source, "bytes=" + byteLimit.ActualBytes, OfficeConversionLossKind.Omission);
                    } else if (item.Exception is OperationCanceledException) {
                        diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ResourceTimeout, "Resource resolution exceeded the configured timeout.", OfficeDiagnosticSeverity.Warning, reference.Source, reference.ResolvedSource, OfficeConversionLossKind.Omission);
                    } else {
                        diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ResourceLoadFailed, "The configured resource resolver failed to load a resource.", OfficeDiagnosticSeverity.Warning, reference.Source, item.Exception.GetType().Name, OfficeConversionLossKind.Omission);
                    }
                    continue;
                }

                ResourceResolution resolution = item.Resolution;
                if (!resolution.IsHandled) {
                    continue;
                }

                if (!markAttemptedBeforeResolve) {
                    result.MarkAttempted(reference);
                }
                HtmlResolvedResource? resource = resolution.Resource;
                if (resource == null) {
                    // The font-face loader reports loss when no source in the face is usable.
                    // A missing alternate URL by itself does not imply a rendered omission.
                    bool fontCandidate = reference.Kind == HtmlResourceKind.Font;
                    diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ResourceUnavailable, "The configured resource resolver did not return content.",
                        fontCandidate ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning, reference.Source, reference.ResolvedSource,
                        fontCandidate ? OfficeConversionLossKind.None : OfficeConversionLossKind.Omission);
                    result.RecordMissingCssImage(reference);
                    continue;
                }

                Uri resourceUri = item.Uri;
                if (resource.FinalUri?.IsAbsoluteUri == true) {
                    if (!resource.FinalUri.Equals(item.Uri)
                        && !ApproveFinalResourceUri(reference, resource.FinalUri, resourcePolicy, diagnostics)) continue;
                    resourceUri = resource.FinalUri;
                }

                if (!result.TryAccept(
                        reference,
                        resource,
                        out bool stopAfterResource,
                        out bool alreadyAccepted,
                        item.Uri)) {
                    if (stopAfterResource) stop = true;
                    continue;
                }
                result.TryAddRequestIdentity(GetSeenKey(reference.Kind, resourceUri.AbsoluteUri));
                if (alreadyAccepted) {
                    AliasAcceptedRequests(result, requestAliases, reference.Kind, item.Uri);
                    continue;
                }
                if (archiveResources && reference.Kind == HtmlResourceKind.Image &&
                    resource.ContentType.Split(';')[0].Trim().Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
                    try {
                        foreach (var dependency in HtmlResourcePipeline.BuildSvgArchiveManifest(resource.EncodedBytes, resourceUri, resourceOptions).Resources)
                            pending.Enqueue(new PendingResource(dependency, pendingResource.ImportDepth));
                    } catch (Exception error) when (error is System.Xml.XmlException || error is InvalidDataException || error is ArgumentException) {
                        diagnostics.Add("OfficeIMO.Html.Archive", "HTML_ARCHIVE_SVG_INVALID", error.Message,
                            OfficeDiagnosticSeverity.Error, reference.Source, null, OfficeConversionLossKind.Failure);
                    }
                }
                if (reference.Kind == HtmlResourceKind.Stylesheet
                    && resource.TryGetStylesheetText(out string css)) {
                    if (cssBudget != null
                        && !HtmlRenderStylesheetApplier.TryReserveCss(cssBudget, resource.EncodedBytes.LongLength, reference.Source, diagnostics)) {
                        result.MarkStylesheetRejected(reference);
                        AliasAcceptedRequests(result, requestAliases, reference.Kind, item.Uri);
                        continue;
                    }

                    if (cssBudget != null) result.MarkStylesheetBudgeted(reference);
                    EnqueueStylesheetResources(
                        pending,
                        css,
                        resourceUri,
                        pendingResource.ImportDepth,
                        resourceOptions,
                        result.MaxStylesheetImportDepth,
                        diagnostics,
                        result,
                        archiveResources,
                        options.ExternalStylesheets);
                }
                AliasAcceptedRequests(result, requestAliases, reference.Kind, item.Uri);
            }
        }

        return result;
    }

    private static async Task<CompletedResolution> ResolvePendingAsync(
        PendingResource pending,
        Uri uri,
        TimeSpan resourceTimeout,
        ResourceResolver resolver,
        Func<bool> tryReserveAdditionalRequest,
        CancellationToken cancellationToken) {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(resourceTimeout);
        try {
            HtmlResourceReference reference = pending.Reference;
            var request = new HtmlRenderResourceRequest(uri, reference.Source, reference.Kind,
                tryReserveAdditionalRequest);
            ResourceResolution resolution = await resolver(request, timeout.Token).ConfigureAwait(false);
            timeout.Token.ThrowIfCancellationRequested();
            return new CompletedResolution(pending, uri, resolution, null);
        } catch (Exception exception) {
            return new CompletedResolution(pending, uri, default, exception);
        }
    }

    private static void EnqueueStylesheetResources(
        Queue<PendingResource> pending,
        string css,
        Uri stylesheetUri,
        int importDepth,
        HtmlResourcePipelineOptions resourceOptions,
        int maxStylesheetImportDepth,
        HtmlDiagnosticReport diagnostics,
        HtmlResourceSession resources,
        bool archiveResources,
        HtmlResourcePipeline.ExternalStylesheetCache? cache) {
        HtmlExternalStylesheetAnalysis analysis = cache?.Analyze(css, stylesheetUri, resourceOptions, archiveResources)
            ?? HtmlResourcePipeline.AnalyzeExternalStylesheet(css, stylesheetUri, resourceOptions, includeInactiveResources: archiveResources);
        foreach (HtmlResourceReference reference in analysis.ImageResources.Concat(analysis.DeferredImageResources)) resources.RegisterImagePlan(reference);
        foreach (HtmlResourceReference imageResource in analysis.ImageResources) {
            if (imageResource.IsAllowed) {
                pending.Enqueue(new PendingResource(imageResource, importDepth));
            } else {
                diagnostics.Add(
                    ComponentName,
                    imageResource.DiagnosticCode.Length == 0 ? global::OfficeIMO.OfficeDiagnosticCodes.ImageResourceRejectedByPolicy : imageResource.DiagnosticCode,
                    "A stylesheet image source was rejected by the configured URL policy.",
                    OfficeDiagnosticSeverity.Warning,
                    imageResource.Source,
                    stylesheetUri.AbsoluteUri);
            }
        }

        foreach (HtmlResourceReference fontResource in analysis.FontResources) {
            if (fontResource.IsAllowed) {
                pending.Enqueue(new PendingResource(fontResource, importDepth));
            } else {
                diagnostics.Add(
                    ComponentName,
                    fontResource.DiagnosticCode.Length == 0 ? "FontResourceRejectedByPolicy" : fontResource.DiagnosticCode,
                    "A stylesheet font source was rejected by the configured URL policy.",
                    OfficeDiagnosticSeverity.Warning,
                    fontResource.Source,
                    stylesheetUri.AbsoluteUri);
            }
        }

        foreach (HtmlExternalStylesheetImport import in analysis.Imports) {
            if (!archiveResources && !import.IsApplicable) {
                continue;
            }

            HtmlResourceReference reference = import.Reference;
            if (!reference.IsAllowed) {
                diagnostics.Add(
                    ComponentName,
                    reference.DiagnosticCode.Length == 0 ? global::OfficeIMO.OfficeDiagnosticCodes.StylesheetResourceRejectedByPolicy : reference.DiagnosticCode,
                    "A stylesheet import was rejected by the configured URL policy.",
                    OfficeDiagnosticSeverity.Warning,
                    reference.Source,
                    stylesheetUri.AbsoluteUri);
                continue;
            }

            if (importDepth >= maxStylesheetImportDepth) {
                diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.StylesheetImportDepthExceeded,
                    "Stylesheet imports exceeded the configured recursion depth.",
                    OfficeDiagnosticSeverity.Error,
                    reference.Source,
                    "limit=" + maxStylesheetImportDepth);
                continue;
            }

            pending.Enqueue(new PendingResource(reference, importDepth + 1));
        }
    }

    private static bool IsLoadableKind(HtmlResourceKind kind) =>
        kind == HtmlResourceKind.Image || kind == HtmlResourceKind.Stylesheet || kind == HtmlResourceKind.Font;

    private static string GetSeenKey(HtmlResourceKind kind, string resolvedSource) =>
        string.Concat(((int)kind).ToString(System.Globalization.CultureInfo.InvariantCulture), "\n", resolvedSource);
}
