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
    private AnalysisViews? _views;
    private readonly HtmlDiagnosticReport _diagnostics = new HtmlDiagnosticReport();
    private readonly object _diagnosticSync = new object();
    private readonly object _analysisSync = new object();
    private Dictionary<HtmlConversionTarget, HtmlConversionPreflight>? _preflight;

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
    }

    // Many conversions read only the source document, so the other views are set up on first use.
    private AnalysisViews Views {
        get {
            AnalysisViews? views = Volatile.Read(ref _views);
            if (views != null) return views;
            views = new AnalysisViews(this);
            return Interlocked.CompareExchange(ref _views, views, null) ?? views;
        }
    }

    private sealed class AnalysisViews {
        internal AnalysisViews(HtmlConversionDocument owner) {
            HtmlLoadOptions options = owner._options;
            AdapterDocument = new Lazy<IHtmlDocument>(owner.BuildAdapterDocument, LazyThreadSafetyMode.ExecutionAndPublication);
            LogicalDocument = new Lazy<HtmlLogicalDocument>(
                () => owner.AnalyzeSource(source => HtmlLogicalDocumentBuilder.FromDocument(source, options.BodyContentsOnly)),
                LazyThreadSafetyMode.ExecutionAndPublication);
            SemanticDocument = new Lazy<HtmlSemanticDocument>(
                () => owner.AnalyzeSource(() => HtmlSemanticDocumentBuilder.FromDocument(
                    AdapterDocument.Value,
                    owner._mediaContext,
                    options.Limits)),
                LazyThreadSafetyMode.ExecutionAndPublication);
            StyleSummary = new Lazy<HtmlComputedStyleSummary>(
                () => owner.AnalyzeSource(source => HtmlComputedStyleEngine.Summarize(HtmlComputedStyleEngine.Compute(source, owner._mediaContext, options.Limits))),
                LazyThreadSafetyMode.ExecutionAndPublication);
            ResourceManifest = new Lazy<HtmlResourceManifest>(
                () => owner.AnalyzeSource(source => HtmlResourcePipeline.BuildManifest(source, options.ToResourcePipelineOptions())),
                LazyThreadSafetyMode.ExecutionAndPublication);
            ResourcePlan = new Lazy<HtmlResourceDependencyPlan>(
                () => HtmlResourceDependencyPlanner.Create(ResourceManifest.Value),
                LazyThreadSafetyMode.ExecutionAndPublication);
            NormalizedHtml = new Lazy<string>(
                () => options.IncludeNormalizedHtml
                    ? owner.AnalyzeSource(source => HtmlNormalizer.Normalize(source, ConfigureNormalization(source, options)))
                    : string.Empty,
                LazyThreadSafetyMode.ExecutionAndPublication);
        }

        internal Lazy<IHtmlDocument> AdapterDocument { get; }
        internal Lazy<HtmlLogicalDocument> LogicalDocument { get; }
        internal Lazy<HtmlSemanticDocument> SemanticDocument { get; }
        internal Lazy<HtmlComputedStyleSummary> StyleSummary { get; }
        internal Lazy<HtmlResourceManifest> ResourceManifest { get; }
        internal Lazy<HtmlResourceDependencyPlan> ResourcePlan { get; }
        internal Lazy<string> NormalizedHtml { get; }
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

    /// <param name="mediaContext">The media whose rules apply, or null for that of the document.</param>
    /// <param name="cancellationToken">Cancels the conversion.</param>
    /// <param name="keep">Keeps the normalized document for further conversions. Without it a single conversion needs no copy.</param>
    internal IHtmlDocument CreateNativeDocumentForConversion(HtmlCssMediaContext? mediaContext, CancellationToken cancellationToken, bool keep = true) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlCssMediaContext effectiveMedia = mediaContext ?? _mediaContext;
        // A cancelled per-operation factory must not poison the shared Lazy with a cached exception.
        IHtmlDocument document;
        if (Views.AdapterDocument.IsValueCreated || keep && !cancellationToken.CanBeCanceled) {
            IHtmlDocument canonical = Views.AdapterDocument.Value;
            lock (_analysisSync) document = HtmlDocumentParser.CloneDocument(canonical, cancellationToken);
        } else {
            document = BuildAdapterDocument(cancellationToken);
        }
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
        if (mediaContext == _mediaContext) return Views.SemanticDocument.Value;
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
        IHtmlDocument canonical = Views.AdapterDocument.Value;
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
        return AnalyzeSource(source => {
            // Most long documents are parsed, rendered once and dropped, so the renderer gets the parsed tree itself
            // instead of a copy. A later reader parses the text again and keeps that tree.
            if (!_releasedSourceDocument && _sourceDocument != null && SourceHtml.Length >= LongSourceCharacters) {
                _releasedSourceDocument = true;
                _sourceDocument = null;
                HtmlDocumentParser.ReleaseSourcePositions(source);
                return source;
            }
            return HtmlDocumentParser.CloneDocument(source);
        });
    }

    private const int LongSourceCharacters = 1_000_000;
    private bool _releasedSourceDocument;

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
    public HtmlLogicalDocument LogicalDocument => Views.LogicalDocument.Value;

    /// <summary>Typed semantic structure interpreted once for generic native target adapters.</summary>
    public HtmlSemanticDocument SemanticDocument => Views.SemanticDocument.Value;

    /// <summary>
    /// Predicts supported, approximated, and omitted source features for a target before artifact creation.
    /// Results are cached per prepared document and target.
    /// </summary>
    public HtmlConversionPreflight AnalyzeFor(HtmlConversionTarget target) {
        if (!Enum.IsDefined(typeof(HtmlConversionTarget), target)) throw new ArgumentOutOfRangeException(nameof(target));
        lock (_analysisSync) {
            _preflight ??= new Dictionary<HtmlConversionTarget, HtmlConversionPreflight>();
            if (_preflight.TryGetValue(target, out HtmlConversionPreflight? result)) return result;
            result = HtmlConversionPreflightAnalyzer.Analyze(this, target);
            _preflight[target] = result;
            return result;
        }
    }

    /// <summary>Compact computed-style capability summary.</summary>
    public HtmlComputedStyleSummary StyleSummary => Views.StyleSummary.Value;

    /// <summary>Raw resource manifest discovered in document order.</summary>
    public HtmlResourceManifest ResourceManifest => Views.ResourceManifest.Value;

    /// <summary>Resource dependency plan grouped for adapters, reports, and gallery manifests.</summary>
    public HtmlResourceDependencyPlan ResourcePlan => Views.ResourcePlan.Value;

    /// <summary>Effective base URI used to resolve relative resources, including a document <c>base</c> element when present.</summary>
    public Uri? BaseUri { get; }

    /// <summary>Caller-provided page URI before a document <c>base</c> element is applied.</summary>
    internal Uri? FallbackBaseUri { get; }

    // Local file resources are bounded by the directory of the file the document was loaded from, or by the
    // caller's base URI for a document parsed from text. A <base> element never moves it.
    internal Uri? LocalResourceBoundaryUri => _options.SourceFileUri ?? FallbackBaseUri;

    /// <summary>Policy-aware normalized HTML, or an empty string when normalization was disabled.</summary>
    public string NormalizedHtml => Views.NormalizedHtml.Value;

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
            if (_sourceDocument == null && _releasedSourceDocument && !_document.IsValueCreated)
                _sourceDocument = HtmlConversionInputGuard.ParseDocument(SourceHtml, _options.Limits, cancellationToken);
            return analysis(_sourceDocument ?? NativeDomBridge.GetNativeDocument(_document.Value, cancellationToken));
        }
    }

    private T AnalyzeSource<T>(Func<T> analysis) {
        lock (_analysisSync) return analysis();
    }
}
