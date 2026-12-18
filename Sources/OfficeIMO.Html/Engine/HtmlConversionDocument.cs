using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Canonical OfficeIMO HTML conversion document shared by target adapters.
/// </summary>
public sealed partial class HtmlConversionDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Html;

    /// <summary>Completes the document lifetime. The in-memory model holds no open input stream.</summary>
    public void Dispose() { }

    private IHtmlDocument? _sourceDocument;
    private readonly Lazy<Dom.HtmlDocument> _document;
    private readonly HtmlLoadOptions _options;
    private readonly HtmlCssMediaContext _mediaContext;
    private readonly Lazy<IHtmlDocument> _adapterDocument;
    private readonly Lazy<HtmlLogicalDocument> _logicalDocument;
    private readonly Lazy<HtmlSemanticDocument> _semanticDocument;
    private readonly Lazy<HtmlComputedStyleSummary> _styleSummary;
    private readonly Lazy<HtmlResourceManifest> _resourceManifest;
    private readonly Lazy<HtmlResourceDependencyPlan> _resourcePlan;
    private readonly Lazy<string> _normalizedHtml;
    private readonly HtmlDiagnosticReport _diagnostics = new HtmlDiagnosticReport();
    private readonly object _diagnosticSync = new object();
    private readonly object _analysisSync = new object();
    private readonly Dictionary<HtmlConversionTarget, HtmlConversionPreflight> _preflight = new Dictionary<HtmlConversionTarget, HtmlConversionPreflight>();

    internal HtmlConversionDocument(
        string sourceHtml,
        IHtmlDocument sourceDocument,
        HtmlLoadOptions options,
        Uri? baseUri,
        Dom.HtmlDocument? sourceSnapshot = null) {
        SourceHtml = sourceHtml ?? throw new ArgumentNullException(nameof(sourceHtml));
        _sourceDocument = sourceDocument ?? throw new ArgumentNullException(nameof(sourceDocument));
        _document = new Lazy<Dom.HtmlDocument>(() => {
            if (sourceSnapshot != null) return sourceSnapshot;
            return AnalyzeSource(source => {
                Dom.HtmlDocument owned;
                try {
                    owned = NativeDomBridge.Import(source, new Dom.HtmlParseOptions {
                        MaxInputCharacters = options.Limits.MaxInputCharacters,
                        MaxNodes = options.Limits.MaxHtmlNodes,
                        MaxDepth = options.Limits.MaxHtmlDepth
                    }).Freeze();
                } catch (HtmlLimitExceededException exception) {
                    throw HtmlLimitConversion.ToConversionLimit(exception);
                }
                // The immutable owned snapshot now carries the canonical structure. Its provider
                // projection is weakly cached and can be reconstructed structurally when needed.
                _sourceDocument = null;
                return owned;
            });
        }, LazyThreadSafetyMode.ExecutionAndPublication);
        HasExplicitDocumentEnvelope = sourceDocument.Doctype != null ||
            sourceSnapshot?.DocumentElement?.SourceIndex >= 0 || sourceSnapshot?.Head?.SourceIndex >= 0 || sourceSnapshot?.Body?.SourceIndex >= 0 ||
            sourceDocument.DocumentElement?.SourceReference?.Position.Index >= 0 ||
            sourceDocument.Head?.SourceReference?.Position.Index >= 0 ||
            sourceDocument.Body?.SourceReference?.Position.Index >= 0;
        if (sourceSnapshot != null) _sourceDocument = null;
        // Parse owns this already-resolved snapshot; retaining it avoids cloning the full policy
        // and limits graph a second time before any lazy projection has been requested.
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _mediaContext = _options.Profile == HtmlConversionProfile.HighFidelityPrint
            ? HtmlCssMediaContext.Print
            : HtmlCssMediaContext.Screen;
        ProfileContract = HtmlConversionProfileContracts.Get(_options.Profile);
        Trust = _options.Trust;
        BaseUri = baseUri;
        FallbackBaseUri = _options.BaseUri;
        _adapterDocument = new Lazy<IHtmlDocument>(BuildAdapterDocument, LazyThreadSafetyMode.ExecutionAndPublication);
        _logicalDocument = new Lazy<HtmlLogicalDocument>(
            () => AnalyzeSource(source => HtmlLogicalDocumentBuilder.FromDocument(source, _options.BodyContentsOnly)),
            LazyThreadSafetyMode.ExecutionAndPublication);
        _semanticDocument = new Lazy<HtmlSemanticDocument>(
            () => AnalyzeSource(() => HtmlSemanticDocumentBuilder.FromDocument(
                _adapterDocument.Value,
                _mediaContext,
                _options.Limits)),
            LazyThreadSafetyMode.ExecutionAndPublication);
        _styleSummary = new Lazy<HtmlComputedStyleSummary>(
            () => AnalyzeSource(source => HtmlComputedStyleEngine.Summarize(HtmlComputedStyleEngine.Compute(source, _mediaContext, _options.Limits))),
            LazyThreadSafetyMode.ExecutionAndPublication);
        _resourceManifest = new Lazy<HtmlResourceManifest>(
            () => AnalyzeSource(source => HtmlResourcePipeline.BuildManifest(source, _options.ToResourcePipelineOptions())),
            LazyThreadSafetyMode.ExecutionAndPublication);
        _resourcePlan = new Lazy<HtmlResourceDependencyPlan>(
            () => HtmlResourceDependencyPlanner.Create(_resourceManifest.Value),
            LazyThreadSafetyMode.ExecutionAndPublication);
        _normalizedHtml = new Lazy<string>(
            () => _options.IncludeNormalizedHtml
                ? AnalyzeSource(source => HtmlNormalizer.Normalize(source, ConfigureNormalization(source, _options)))
                : string.Empty,
            LazyThreadSafetyMode.ExecutionAndPublication);
    }

    /// <summary>Original HTML supplied by the caller.</summary>
    public string SourceHtml { get; }

    /// <summary>Owned, immutable source DOM. Access does not normalize content, fetch resources or execute scripts.</summary>
    public Dom.HtmlDocument Document => _document.Value;

    /// <summary>
    /// Gets whether the parsed source contained an actual document envelope tag or doctype.
    /// Text in comments, escaped markup, and prefix tags such as <c>bodyguard</c> do not count.
    /// </summary>
    internal bool HasExplicitDocumentEnvelope { get; }

    /// <summary>
    /// Creates an independent policy-normalized DOM for the conversion profile's default media context.
    /// </summary>
    internal Dom.HtmlDocument CreateDocumentForConversion() => CreateDocumentForConversion(_mediaContext, CancellationToken.None);

    /// <summary>Creates an independent policy-normalized DOM with cooperative cancellation.</summary>
    internal Dom.HtmlDocument CreateDocumentForConversion(CancellationToken cancellationToken) =>
        CreateDocumentForConversion(_mediaContext, cancellationToken);

    /// <summary>
    /// Creates a policy-normalized DOM filtered for a target media context without reparsing source HTML or mutating shared state.
    /// </summary>
    /// <param name="mediaContext">Screen or print media context selected by the target adapter.</param>
    /// <returns>An independent DOM clone that the target adapter may safely mutate.</returns>
    internal Dom.HtmlDocument CreateDocumentForConversion(HtmlCssMediaContext mediaContext) =>
        CreateDocumentForConversion(mediaContext, CancellationToken.None);

    /// <summary>Creates an independent policy-normalized DOM for the selected media context with cooperative cancellation.</summary>
    /// <param name="mediaContext">Screen or print media context selected by the target adapter.</param>
    /// <param name="cancellationToken">Cancels normalization, cloning, media filtering and owned-DOM projection.</param>
    /// <returns>An independent DOM clone that the target adapter may safely mutate.</returns>
    internal Dom.HtmlDocument CreateDocumentForConversion(HtmlCssMediaContext mediaContext, CancellationToken cancellationToken) =>
        NativeDomBridge.Import(CreateNativeDocumentForConversion(mediaContext, cancellationToken), cancellationToken: cancellationToken);

    /// <summary>Native DOM boundary retained for the existing format/CSS implementation.</summary>
    internal IHtmlDocument CreateNativeDocumentForConversion(HtmlCssMediaContext? mediaContext = null) =>
        CreateNativeDocumentForConversion(mediaContext, CancellationToken.None);

    internal IHtmlDocument CreateNativeDocumentForConversion(HtmlCssMediaContext? mediaContext, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlCssMediaContext effectiveMedia = mediaContext ?? _mediaContext;
        // A cancelled per-operation factory must not poison the shared Lazy with a cached exception.
        IHtmlDocument canonical = !cancellationToken.CanBeCanceled || _adapterDocument.IsValueCreated
            ? _adapterDocument.Value : BuildAdapterDocument(cancellationToken);
        IHtmlDocument document;
        lock (_analysisSync) document = HtmlDocumentParser.CloneDocument(canonical, cancellationToken);
        var diagnostics = new HtmlDiagnosticReport();
        HtmlActiveMediaFilter.Filter(document, effectiveMedia, diagnostics, cancellationToken);
        if (diagnostics.Count > 0) {
            lock (_diagnosticSync) _diagnostics.AddRange(diagnostics);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return document;
    }

    /// <summary>
    /// Builds the shared semantic projection in the media context requested by a native target adapter.
    /// </summary>
    internal HtmlSemanticDocument CreateSemanticDocumentForConversion(HtmlCssMediaContext mediaContext) {
        if (!Enum.IsDefined(typeof(HtmlCssMediaContext), mediaContext)) throw new ArgumentOutOfRangeException(nameof(mediaContext));
        if (mediaContext == _mediaContext) return _semanticDocument.Value;
        IHtmlDocument document = CreateNativeDocumentForConversion(mediaContext);
        return AnalyzeSource(() => HtmlSemanticDocumentBuilder.FromDocument(document, mediaContext, _options.Limits));
    }

    /// <summary>
    /// Creates an independent clone of the canonical source DOM for adapters that must apply
    /// their own element filters before URL resolution. Parsing remains owned by OfficeIMO.Html.
    /// </summary>
    internal IHtmlDocument CreateSourceDocumentForConversion() => CreateSourceDocumentForConversion(default);

    internal IHtmlDocument CreateSourceDocumentForConversion(System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return AnalyzeSource(source => HtmlDocumentParser.CloneDocument(source, cancellationToken), cancellationToken);
    }

    /// <summary>
    /// Projects the canonical source DOM under the document's analysis lock. The projection must
    /// treat the supplied document as read-only and must not retain it after the callback returns.
    /// </summary>
    internal T ProjectSourceDocument<T>(Func<IHtmlDocument, T> projection, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(projection);
        return AnalyzeSource(projection, cancellationToken);
    }

    /// <summary>Counts the source nodes covered by the shared parser budget, including template and srcdoc trees.</summary>
    internal int CountSourceNodes(CancellationToken cancellationToken) =>
        AnalyzeSource(source => HtmlConversionInputGuard.ValidateDocument(source, _options.Limits, cancellationToken), cancellationToken);

    /// <summary>
    /// Creates a policy-normalized adapter DOM without selecting a media context. Structural
    /// adapters can preserve responsive alternatives while still inheriting the document's trust
    /// and URL decisions.
    /// </summary>
    internal IHtmlDocument CreatePolicyNormalizedDocumentForConversion() {
        IHtmlDocument canonical = _adapterDocument.Value;
        lock (_analysisSync) return HtmlDocumentParser.CloneDocument(canonical);
    }

    /// <summary>
    /// Policy-normalizes an independently prepared source clone and correlates retained elements
    /// through a per-operation side table, without adding transport attributes to the markup.
    /// </summary>
    internal IHtmlDocument CreatePolicyNormalizedDocumentForConversion(IHtmlDocument preparedDocument,
        Action<IElement, IElement>? elementNormalized = null) {
        ArgumentNullException.ThrowIfNull(preparedDocument);
        return AnalyzeSource(() => {
            IHtmlDocument normalized = HtmlNormalizer.NormalizeToDocument(
                preparedDocument,
                ConfigureAdapterNormalization(preparedDocument, _options), elementNormalized: elementNormalized);
            HtmlConversionInputGuard.ValidateDocument(normalized, _options.Limits);
            return normalized;
        });
    }

    /// <summary>
    /// Creates an unfiltered source DOM for renderers that apply their own concrete viewport,
    /// hyperlink, and resource policies. This keeps an explicitly configured resolver capable of
    /// authorizing a source that a generic untrusted adapter would omit.
    /// </summary>
    internal IHtmlDocument CreateDocumentForRendering() {
        return AnalyzeSource(source => HtmlDocumentParser.CloneDocument(source));
    }

    /// <summary>Shared limits snapshot used by target adapters and renderers.</summary>
    internal HtmlConversionLimits Limits => _options.Limits.Clone();

    /// <summary>Default media context selected by the shared conversion profile.</summary>
    internal HtmlCssMediaContext MediaContext => _mediaContext;

    /// <summary>Hyperlink policy snapshot supplied at the shared input boundary.</summary>
    internal HtmlUrlPolicy HyperlinkUrlPolicy => _options.UrlPolicy.Clone();

    /// <summary>Resource policy snapshot supplied at the shared input boundary.</summary>
    internal HtmlUrlPolicy ResourceUrlPolicy => _options.ResourceUrlPolicy.Clone();

    /// <summary>True when the resource policy is the trust default rather than one the caller supplied.</summary>
    internal bool UsesDefaultResourceUrlPolicy => _options.UsesDefaultResourceUrlPolicy;

    /// <summary>Profile contract advertised to target adapters and galleries.</summary>
    public HtmlConversionProfileContract ProfileContract { get; }

    /// <summary>Caller-assigned input trust boundary used by downstream adapters.</summary>
    public HtmlInputTrust Trust { get; }

    /// <summary>Normalized logical structure used for semantic scoring and adapter planning.</summary>
    public HtmlLogicalDocument LogicalDocument => _logicalDocument.Value;

    /// <summary>Typed semantic structure interpreted once for generic native target adapters.</summary>
    public HtmlSemanticDocument SemanticDocument => _semanticDocument.Value;

    /// <summary>
    /// Predicts supported, approximated, and omitted source features for a target before artifact creation.
    /// Results are cached per prepared document and target.
    /// </summary>
    public HtmlConversionPreflight AnalyzeFor(HtmlConversionTarget target) {
        if (!Enum.IsDefined(typeof(HtmlConversionTarget), target)) throw new ArgumentOutOfRangeException(nameof(target));
        lock (_analysisSync) {
            if (_preflight.TryGetValue(target, out HtmlConversionPreflight? result)) return result;
            result = HtmlConversionPreflightAnalyzer.Analyze(this, target);
            _preflight[target] = result;
            return result;
        }
    }

    /// <summary>Compact computed-style capability summary.</summary>
    public HtmlComputedStyleSummary StyleSummary => _styleSummary.Value;

    /// <summary>Raw resource manifest discovered in document order.</summary>
    public HtmlResourceManifest ResourceManifest => _resourceManifest.Value;

    /// <summary>Resource dependency plan grouped for adapters, reports, and gallery manifests.</summary>
    public HtmlResourceDependencyPlan ResourcePlan => _resourcePlan.Value;

    /// <summary>Effective base URI used to resolve relative resources, including a document <c>base</c> element when present.</summary>
    public Uri? BaseUri { get; }

    /// <summary>Caller-provided page URI before a document <c>base</c> element is applied.</summary>
    internal Uri? FallbackBaseUri { get; }

    // Local file resources are bounded by the directory of the file the document was loaded from, or by the
    // caller's base URI for a document parsed from text. A <base> element never moves it.
    internal Uri? LocalResourceBoundaryUri => _options.SourceFileUri ?? FallbackBaseUri;

    /// <summary>Policy-aware normalized HTML, or an empty string when normalization was disabled.</summary>
    public string NormalizedHtml => _normalizedHtml.Value;

    /// <summary>Diagnostics emitted while lazily preparing shared conversion views.</summary>
    public IReadOnlyList<HtmlDiagnostic> Diagnostics {
        get {
            lock (_diagnosticSync) return _diagnostics.Diagnostics.ToArray();
        }
    }

    /// <summary>HTML text target adapters should use when no adapter-specific source preference is configured.</summary>
    public string HtmlForConversion {
        get {
            IHtmlDocument document = CreateNativeDocumentForConversion();
            return document.DocumentElement?.OuterHtml ?? SourceHtml;
        }
    }

    private IHtmlDocument BuildAdapterDocument() => BuildAdapterDocument(CancellationToken.None);

    private IHtmlDocument BuildAdapterDocument(CancellationToken cancellationToken) {
        return AnalyzeSource(source => {
            IHtmlDocument document = HtmlNormalizer.NormalizeToDocument(source, ConfigureAdapterNormalization(source, _options), cancellationToken);
            HtmlConversionInputGuard.ValidateDocument(document, _options.Limits, cancellationToken);
            return document;
        }, cancellationToken);
    }

    private T AnalyzeSource<T>(Func<IHtmlDocument, T> analysis, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        lock (_analysisSync) {
            cancellationToken.ThrowIfCancellationRequested();
            IHtmlDocument source = _sourceDocument ?? NativeDomBridge.GetNativeDocument(_document.Value, cancellationToken);
            return analysis(source);
        }
    }

    private T AnalyzeSource<T>(Func<T> analysis) {
        lock (_analysisSync) return analysis();
    }
}
