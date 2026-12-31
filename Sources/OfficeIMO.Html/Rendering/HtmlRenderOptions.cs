using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Shared layout and safety options used by HTML image and PDF rendering.
/// </summary>
/// <remarks>
/// Lengths are CSS pixels, so <see cref="OfficeImageExportOptions.Scale"/> 1 renders one CSS pixel as one output pixel
/// (96 DPI). Surfaces are selected with <see cref="OfficeImageExportOptions.PageSelector"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public partial class HtmlRenderOptions : OfficeImageExportOptions {
    private readonly List<string> _additionalStylesheets = new List<string>();
    private HtmlRenderMediaFeatures _mediaFeatures = new HtmlRenderMediaFeatures();
    private HtmlUrlPolicy _urlPolicy = HtmlUrlPolicy.CreateOfficeIMOProfile();

    /// <summary>CSS reference pixel density used for physical page conversion.</summary>
    public const double CssPixelsPerInch = 96D;


    /// <summary>Creates the default paged print configuration. Select <see cref="HtmlRenderMode.Continuous"/> for an unpaginated screenshot.</summary>
    public HtmlRenderOptions() {
        PageSize = OfficePageSizes.A4;
        Margins = HtmlRenderMargins.All(48D);
    }

    /// <summary>Creates an independent copy of shared HTML rendering settings.</summary>
    /// <param name="source">Settings to copy.</param>
    protected HtmlRenderOptions(HtmlRenderOptions source) : this() {
        ArgumentNullException.ThrowIfNull(source);
        source.CopyTo(this);
    }

    /// <summary>Layout mode. Defaults to paged print output; select Continuous for an unpaginated screenshot.</summary>
    public HtmlRenderMode Mode { get; set; } = HtmlRenderMode.Paged;

    /// <summary>
    /// Named render profile that fixes CSS media, layout surface and pagination together. When null, the profile follows
    /// <see cref="Mode"/>: paged output uses print, continuous output uses a full screen page. PDF conversion uses print
    /// unless a profile is set.
    /// </summary>
    public HtmlRenderIntentProfile? Profile { get; set; }

    /// <summary>Pages or surfaces the render keeps. When null, the profile's default page set applies.</summary>
    public HtmlRenderPageSet? PageSet { get; set; }

    /// <summary>Where the rendered document came from: static source, an edited snapshot or a captured runtime state.</summary>
    public HtmlRenderDocumentState DocumentState { get; set; } = HtmlRenderDocumentState.StaticSource;

    /// <summary>
    /// Whether shadow roots written as HTML templates are composed into static render content.
    /// <see cref="HtmlSerializedShadowRoots.Auto"/> renders declarative <c>template shadowrootmode</c> roots everywhere and
    /// Chromium's <c>template shadowmode</c> snapshots for MHTML sources. The snapshots are a diagnosed approximation.
    /// </summary>
    public HtmlSerializedShadowRoots SerializedShadowRoots { get; set; }

    /// <summary>Viewport width for continuous rendering and print-fit media selection, in CSS pixels.</summary>
    public double ViewportWidth { get; set; } = 816D;

    /// <summary>
    /// Viewport height for continuous rendering, in CSS pixels. When set, a continuous surface is at least this tall and grows with
    /// longer content, and viewport units, height media queries and the initial containing block use it. When null (the default),
    /// the surface fits its content: viewport units and height media queries use 1056 CSS pixels and the initial containing block
    /// uses the content height. The screen viewport profile clips the surface to this height, so it needs a value.
    /// </summary>
    public double? ViewportHeight { get; set; }

    /// <summary>Physical page size used by paged rendering.</summary>
    public OfficePageSize PageSize { get; set; }

    /// <summary>When true, generic print <c>@page</c> size and margin declarations override the paged defaults.</summary>
    public bool HonorCssPageRules { get; set; } = true;

    /// <summary>Page or continuous-surface margins measured in CSS pixels.</summary>
    public HtmlRenderMargins Margins { get; set; }

    /// <summary>Default font family used when CSS does not select one.</summary>
    public string DefaultFontFamily { get; set; } = "Arial";

    /// <summary>Resolves the configured default family and installed faces in system-UI or mathematical fallback lists through the owned font
    /// loader. Disable this for a portable render that uses only supplied/document fonts.</summary>
    public bool SystemFontFallback { get; set; } = true;

    /// <summary>Restricts target-approved installed fallback to the fixed mathematical
    /// family set; explicit in-memory and document-embedded faces remain available.</summary>
    internal bool MathOnlySystemFontFallback { get; set; }

    /// <summary>Default CSS font size in pixels.</summary>
    public double DefaultFontSize { get; set; } = 16D;

    // A target writer can supply its fallback font metrics without replacing document fonts.
    internal Func<string, OfficeFontInfo, OfficeFontFaceDescriptor, double?>? FallbackTextMeasurement { get; set; }

    // The same selected fallback face supplies CSS line-box metrics when it is not a document font.
    internal Func<string, OfficeFontInfo, OfficeFontFaceDescriptor, HtmlTextFaceMetrics?>? FallbackTextFaceMetrics { get; set; }

    private double _defaultLineHeight = 1.2D;
    private bool _hasExplicitDefaultLineHeight;

    /// <summary>
    /// Fallback line-height multiplier when selected font metrics are unavailable.
    /// Assign explicitly to override missing or normal CSS line height with this multiplier.
    /// Authored numeric, length and percentage line heights retain precedence.
    /// </summary>
    public double DefaultLineHeight {
        get => _defaultLineHeight;
        set { _defaultLineHeight = value; _hasExplicitDefaultLineHeight = true; }
    }

    internal bool HasExplicitDefaultLineHeight => _hasExplicitDefaultLineHeight;

    /// <summary>
    /// Bounded user-agent style defaults applied before authored CSS.
    /// The document profile preserves the existing OfficeIMO layout contract.
    /// </summary>
    public HtmlRenderUserAgentStyleMode UserAgentStyles { get; set; } = HtmlRenderUserAgentStyleMode.Document;

    // HTML-to-PDF output is read against a browser's print output, so its Document mode keeps the
    // body's eight-pixel inset. Scene, image and editable projections keep the uninset body.
    internal bool UsesBrowserBodyMargin { get; set; }
    // PDF output also takes the browser's spacing of headings, lists, quotes and figures and centers table
    // cells vertically. Image requests made with PDF options switch this off and keep the document spacing.
    internal bool UsesBrowserBlockSpacing { get; set; }

    // Used content widths of query containers from a first layout, so their queries see real sizes.
    internal IReadOnlyDictionary<AngleSharp.Dom.IElement, double>? ContainerInlineSizes { get; set; }

    /// <summary>
    /// Selects the bounded browser user-agent defaults and a generic serif fallback.
    /// Authored CSS continues to override these defaults.
    /// </summary>
    public HtmlRenderOptions UseBrowserUserAgentStyles() {
        UserAgentStyles = HtmlRenderUserAgentStyleMode.Browser;
        DefaultFontFamily = "serif";
        return this;
    }

    /// <summary>Optional caller-owned dictionary or algorithm that overrides embedded language patterns for CSS <c>hyphens:auto</c>.</summary>
    public OfficeTextHyphenationCallback? TextHyphenationCallback { get; set; }

    /// <summary>Uses or clears a shared immutable hyphenation lexicon for CSS <c>hyphens:auto</c>.</summary>
    public HtmlRenderOptions UseTextHyphenationLexicon(OfficeTextHyphenationLexicon? lexicon) {
        TextHyphenationCallback = lexicon?.AsCallback();
        return this;
    }

    /// <summary>Deterministic device and user-preference values exposed to CSS media queries.</summary>
    public HtmlRenderMediaFeatures MediaFeatures {
        get => _mediaFeatures;
        set => _mediaFeatures = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Caller-provided author stylesheets appended after document stylesheets.
    /// Each entry participates in the normal bounded cascade and resource policy.
    /// </summary>
    public IList<string> AdditionalStylesheets => _additionalStylesheets;

    /// <summary>Optional base URI used to resolve links and resource references.</summary>
    public Uri? BaseUri { get; set; }

    /// <summary>URL policy applied before links or resources enter the rendered result.</summary>
    public HtmlUrlPolicy UrlPolicy {
        get => _urlPolicy;
        set => _urlPolicy = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Optional separate policy for images, stylesheets, fonts, and other render resources.
    /// When omitted, <see cref="UrlPolicy"/> is used. This lets package or application resolvers
    /// authorize a resource origin without authorizing the same scheme for emitted hyperlinks.
    /// </summary>
    public HtmlUrlPolicy? ResourceUrlPolicy { get; set; }

    /// <summary>Optional application-supplied asynchronous resolver for policy-approved external resources.</summary>
    public HtmlRenderResourceResolver? ResourceResolver { get; set; }

    // Package-backed adapters use this path for resources that are already retained locally.
    // External application resolvers remain asynchronous and are intentionally not blocked on
    // by the synchronous rendering API.
    internal HtmlRenderSynchronousResourceResolver? SynchronousResourceResolver { get; set; }

    // Set by hosts whose resource policy grants local file access. A document that kept its default
    // resource policy then admits file: resources under the directory of its file base URI.
    internal bool HostAllowsLocalResourcesUnderBase { get; set; }

    /// <summary>Deadline after which one resolver invocation's cancellation token is cancelled.</summary>
    /// <remarks>Resolvers must observe cancellation. The renderer waits for each callback to return and rejects content returned after the deadline.</remarks>
    public TimeSpan ResourceTimeout { get; set; } = TimeSpan.FromSeconds(30D);

    /// <summary>Maximum asynchronous resolver invocations allowed to run concurrently.</summary>
    public int MaxConcurrentResourceLoads { get; set; } = 8;

    /// <summary>Maximum bytes accepted from one resolved resource.</summary>
    public long MaxResourceBytes { get; set; } = 10L * 1024L * 1024L;

    /// <summary>Maximum total bytes accepted from external resources in one render operation.</summary>
    public long MaxTotalResourceBytes { get; set; } = 50L * 1024L * 1024L;

    /// <summary>Maximum number of external resources accepted in one render operation.</summary>
    public int MaxResourceCount { get; set; } = 2_000;

    /// <summary>Maximum resolver invocations attempted in one render operation, including misses and failures.</summary>
    public int MaxResourceRequests { get; set; } = 2_000;

    /// <summary>Maximum recursive <c>@import</c> depth accepted for external stylesheets.</summary>
    public int MaxStylesheetImportDepth { get; set; } = 16;

    /// <summary>Maximum width of any generated image surface in output pixels.</summary>
    public int MaxSurfaceWidth { get; set; } = 32768;

    /// <summary>Maximum height of any generated image surface in output pixels.</summary>
    public int MaxSurfaceHeight { get; set; } = 32768;

    /// <summary>Maximum pages laid out by one paged render operation.</summary>
    public int MaxPages { get; set; } = 10_000;

    /// <summary>Maximum visual nodes materialized while slicing or composing retained surfaces. Unless set, the limit is
    /// 1,000,000 and grows with the size of the document being rendered.</summary>
    public int MaxProjectedVisuals {
        get => _maxProjectedVisuals ?? ScaleToDocument(1_000_000, 20);
        set => _maxProjectedVisuals = value;
    }

    private int? _maxProjectedVisuals;

    /// <summary>Maximum element nesting depth processed by the layout engine.</summary>
    public int MaxLayoutDepth { get; set; } = 256;

    /// <summary>
    /// Maximum UTF-16 characters accepted in the source HTML string. The default leaves enough room for
    /// the default total resource budget when resources are embedded as base64 data URIs.
    /// </summary>
    public int MaxInputCharacters { get; set; } = 72 * 1024 * 1024;

    /// <summary>Maximum DOM nodes accepted after parsing and before style or layout work begins.</summary>
    public int MaxHtmlNodes {
        get => _maxHtmlNodes ?? HtmlConversionLimits.DefaultMaxHtmlNodes;
        set => _maxHtmlNodes = value;
    }

    private int? _maxHtmlNodes;
    internal bool HasExplicitHtmlNodeLimit => _maxHtmlNodes.HasValue;

    // Counted when a render starts, so that work limits the caller did not set allow for a long document
    // while a small one still cannot ask for more than its size explains. A frame shares the limits of its page.
    internal int DocumentNodeCount { get; set; }

    private int ScaleToDocument(int minimum, int perNode) =>
        (int)Math.Min(int.MaxValue, Math.Max(minimum, (long)DocumentNodeCount * perNode));

    /// <summary>Maximum total repeated background-image tiles accepted in one render operation.</summary>
    public int MaxBackgroundImageTiles { get; set; } = 16384;

    /// <summary>Maximum background-image layers accepted on one element.</summary>
    public int MaxBackgroundImageLayers { get; set; } = 32;

    /// <summary>Maximum CSS box-shadow layers accepted on one element.</summary>
    public int MaxBoxShadowLayers { get; set; } = 32;

    /// <summary>Maximum CSS text-shadow layers retained on one element, from 1 to 64.</summary>
    public int MaxTextShadowLayers { get; set; } = 16;

    /// <summary>Maximum characters materialized for a generated CSS leader.</summary>
    public int MaxLeaderCharacters { get; set; } = 65_536;

    /// <summary>Maximum nested SVG <c>foreignObject</c> HTML render depth.</summary>
    public int MaxSvgForeignObjectDepth { get; set; } = 4;

    /// <summary>Maximum DOM nodes accepted by one inline SVG <c>foreignObject</c> HTML viewport.</summary>
    public int MaxSvgForeignObjectHtmlNodes { get; set; } = 1000;

    /// <summary>Maximum nested iframe <c>srcdoc</c> viewports rendered into one output.</summary>
    public int MaxFrameDepth { get; set; } = 8;

    // Propagated only by the managed SVG-to-HTML ownership bridge so recursive image payloads
    // cannot restart the public depth budget from zero.
    internal int SvgForeignObjectDepth { get; set; }

    // Propagated only by the static iframe renderer so nested srcdoc documents cannot
    // restart the public frame-depth budget from zero.
    internal int FrameDepth { get; set; }

    /// <summary>Maximum color stops in one CSS gradient, counting the stops a repeating gradient expands to across its box.</summary>
    public int MaxGradientStops { get; set; } = 512;

    /// <summary>Uniform vector quality segments used when expanding one conic gradient.</summary>
    public int ConicGradientQualitySegments { get; set; } = 360;

    /// <summary>
    /// Maximum tracks that styles can create on either grid axis: those of templates and repeat(), and the rows and columns
    /// that line numbers and spans add. Rows that automatic placement adds for further items do not count, because they grow
    /// with the content; <see cref="MaxLayoutOperations"/> bounds them.
    /// </summary>
    public int MaxGridTracks { get; set; } = 256;

    /// <summary>Maximum generated columns accepted in one multi-column formatting context.</summary>
    public int MaxColumns { get; set; } = 64;

    /// <summary>Maximum rows accepted in one rendered HTML table.</summary>
    public int MaxTableRows { get; set; } = 1_000_000;

    /// <summary>Maximum columns accepted in one rendered HTML table.</summary>
    public int MaxTableColumns { get; set; } = 1_024;

    /// <summary>Maximum candidate edge segments resolved for one collapsed-border table. Unless set, the limit is 100,000
    /// and grows with the size of the document being rendered.</summary>
    public int MaxCollapsedTableBorderSegments {
        get => _maxCollapsedTableBorderSegments ?? ScaleToDocument(100_000, 10);
        set => _maxCollapsedTableBorderSegments = value;
    }

    private int? _maxCollapsedTableBorderSegments;

    /// <summary>Maximum element layout operations allowed in one render. Unless set, the limit is 1,000,000 and grows
    /// with the size of the document being rendered.</summary>
    public int MaxLayoutOperations {
        get => _maxLayoutOperations ?? ScaleToDocument(1_000_000, 100);
        set => _maxLayoutOperations = value;
    }

    private int? _maxLayoutOperations;

    /// <summary>Maximum normalized UTF-16 characters retained in one CSS running-string value.</summary>
    public int MaxRunningStringCharacters { get; set; } = 4_096;

    /// <summary>
    /// Gets the CSS media context selected by an explicit render request, or by the legacy
    /// continuous/screen and paged/print mapping when no request is active.
    /// </summary>
    public HtmlCssMediaContext MediaContext => CssMediaContextOverride ??
        (Mode == HtmlRenderMode.Paged ? HtmlCssMediaContext.Print : HtmlCssMediaContext.Screen);

    /// <summary>Gets the paged surface width in CSS pixels.</summary>
    public double PageWidth => PageSize.Width.ToInches() * CssPixelsPerInch;

    /// <summary>Gets the paged surface height in CSS pixels.</summary>
    public double PageHeight => PageSize.Height.ToInches() * CssPixelsPerInch;

    /// <summary>Creates an independent copy of these settings, including nested options. Values are validated when a render uses them.</summary>
    public new HtmlRenderOptions Clone() => (HtmlRenderOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopyTo(new HtmlRenderOptions());

    // Lets the PDF bridge carry the shared image settings onto PDF image options.
    internal T CopyImageSettingsTo<T>(T target) where T : OfficeImageExportOptions => CopyImageExportOptionsTo(target);

    /// <summary>Copies shared layout and resource settings into a target-specific options instance. Derived clones call this.</summary>
    protected internal T CopyTo<T>(T target) where T : HtmlRenderOptions {
        ArgumentNullException.ThrowIfNull(target);
        CopyImageExportOptionsTo(target);
        target.Mode = Mode;
        target.Profile = Profile;
        target.PageSet = PageSet;
        target.DocumentState = DocumentState;
        target.SerializedShadowRoots = SerializedShadowRoots;
        target.ViewportWidth = ViewportWidth;
        target.ViewportHeight = ViewportHeight;
        target.PageSize = PageSize;
        target.HonorCssPageRules = HonorCssPageRules;
        target.Margins = Margins;
        target.DefaultFontFamily = DefaultFontFamily;
        target.DefaultFontSize = DefaultFontSize;
        target.FallbackTextMeasurement = FallbackTextMeasurement;
        target.SystemFontFallback = SystemFontFallback;
        target.MathOnlySystemFontFallback = MathOnlySystemFontFallback;
        target.FallbackTextFaceMetrics = FallbackTextFaceMetrics;
        target._defaultLineHeight = _defaultLineHeight;
        target._hasExplicitDefaultLineHeight = _hasExplicitDefaultLineHeight;
        target.UserAgentStyles = UserAgentStyles;
        target.UsesBrowserBodyMargin = UsesBrowserBodyMargin;
        target.UsesBrowserBlockSpacing = UsesBrowserBlockSpacing;
        target.ContainerInlineSizes = ContainerInlineSizes;
        target.TextHyphenationCallback = TextHyphenationCallback;
        target.MediaFeatures = MediaFeatures.Clone();
        target._additionalStylesheets.Clear();
        target._additionalStylesheets.AddRange(_additionalStylesheets);
        target.BaseUri = BaseUri;
        target.UrlPolicy = UrlPolicy.Clone();
        target.ResourceUrlPolicy = ResourceUrlPolicy?.Clone();
        target.ResourceResolver = ResourceResolver;
        target.SynchronousResourceResolver = SynchronousResourceResolver;
        target.HostAllowsLocalResourcesUnderBase = HostAllowsLocalResourcesUnderBase;
        target.ResourceTimeout = ResourceTimeout;
        target.MaxConcurrentResourceLoads = MaxConcurrentResourceLoads;
        target.MaxResourceBytes = MaxResourceBytes;
        target.MaxTotalResourceBytes = MaxTotalResourceBytes;
        target.MaxResourceCount = MaxResourceCount;
        target.MaxResourceRequests = MaxResourceRequests;
        target.MaxStylesheetImportDepth = MaxStylesheetImportDepth;
        target.MaxSurfaceWidth = MaxSurfaceWidth;
        target.MaxSurfaceHeight = MaxSurfaceHeight;
        target.MaxPages = MaxPages;
        target._maxProjectedVisuals = _maxProjectedVisuals;
        target.DocumentNodeCount = DocumentNodeCount;
        target.MaxLayoutDepth = MaxLayoutDepth;
        target.MaxInputCharacters = MaxInputCharacters;
        target._maxHtmlNodes = _maxHtmlNodes;
        target.MaxBackgroundImageTiles = MaxBackgroundImageTiles;
        target.MaxBackgroundImageLayers = MaxBackgroundImageLayers;
        target.MaxBoxShadowLayers = MaxBoxShadowLayers;
        target.MaxTextShadowLayers = MaxTextShadowLayers;
        target.MaxLeaderCharacters = MaxLeaderCharacters;
        target.MaxSvgForeignObjectDepth = MaxSvgForeignObjectDepth;
        target.MaxSvgForeignObjectHtmlNodes = MaxSvgForeignObjectHtmlNodes;
        target.SvgForeignObjectDepth = SvgForeignObjectDepth;
        target.MaxFrameDepth = MaxFrameDepth;
        target.FrameDepth = FrameDepth;
        target.MaxGradientStops = MaxGradientStops;
        target.ConicGradientQualitySegments = ConicGradientQualitySegments;
        target.MaxGridTracks = MaxGridTracks;
        target.MaxColumns = MaxColumns;
        target.MaxTableRows = MaxTableRows;
        target.MaxTableColumns = MaxTableColumns;
        target._maxCollapsedTableBorderSegments = _maxCollapsedTableBorderSegments;
        target._maxLayoutOperations = _maxLayoutOperations;
        target.MaxRunningStringCharacters = MaxRunningStringCharacters;
        target.ResponsiveImageCandidateLimit = ResponsiveImageCandidateLimit;
        target.ResponsiveImageSizesCharacterLimit = ResponsiveImageSizesCharacterLimit;
        target.EnableEditableLayoutRegions = EnableEditableLayoutRegions;
        target.OmitLegacyMarkupHints = OmitLegacyMarkupHints;
        target.ImageNormalizationBudget = ImageNormalizationBudget;
        target.CssMediaContextOverride = CssMediaContextOverride;
        target.CssMediaWidthOverride = CssMediaWidthOverride;
        target.CssMediaHeightOverride = CssMediaHeightOverride;
        target.PrintFitContentWidth = PrintFitContentWidth;
        target.PrintFitScale = PrintFitScale;
        target.FlowPlacement = FlowPlacement;
        target.AutoFitWidePrintRoot = AutoFitWidePrintRoot;
        target.PackedTableRowThreshold = PackedTableRowThreshold;
        target.ClipContinuousSurfaceToViewport = ClipContinuousSurfaceToViewport;
        target.PageNumberOffset = PageNumberOffset;
        target.IsPublicationSection = IsPublicationSection;
        target.NamedDestinationPrefix = NamedDestinationPrefix;
        target.AdditionalNamedDestinations = AdditionalNamedDestinations;
        target.ResolveSectionLink = ResolveSectionLink;
        target.StylesheetSyntaxCache = StylesheetSyntaxCache;
        target.ExternalStylesheets = ExternalStylesheets;
        target.SvgSourceCache = SvgSourceCache;
        target.PublicationPageRules = PublicationPageRules;
        target.OperationFontCache = OperationFontCache;
        return target;
    }

    internal HtmlUrlPolicy GetResourceUrlPolicy() => ResourceUrlPolicy ?? UrlPolicy;

    internal int? ResponsiveImageCandidateLimit { get; set; }

    internal int? ResponsiveImageSizesCharacterLimit { get; set; }

    // Render requests decouple CSS media from continuous or paged geometry. Legacy callers
    // leave this unset and retain the historical continuous/screen and paged/print mapping.
    internal HtmlCssMediaContext? CssMediaContextOverride { get; set; }

    // Print fitting can lay out a wider page without changing the viewport
    // against which CSS width media queries were selected.
    internal double? CssMediaWidthOverride { get; set; }
    internal double? CssMediaHeightOverride { get; set; }

    // The PDF adapter may request wider print reflow while CSS @page still owns
    // the physical sheet. Page geometry is expanded only after @page resolves.
    internal double? PrintFitContentWidth { get; set; }

    internal double? PrintFitScale { get; set; }

    internal bool AutoFitWidePrintRoot { get; set; }

    // Set by a file writer whose pages no caller reads. A paged table with at least this many rows keeps
    // its finished body rows packed, which takes far less memory and more time to read.
    internal int? PackedTableRowThreshold { get; set; }

    // Set when the pages continue the flow of another document instead of being whole pages.
    internal HtmlRenderFlowPlacement? FlowPlacement { get; set; }

    internal double CssMediaWidth => CssMediaWidthOverride
        ?? (Mode == HtmlRenderMode.Paged ? PageWidth : ViewportWidth);

    internal double CssMediaHeight => CssMediaHeightOverride
        ?? (Mode == HtmlRenderMode.Paged ? PageHeight : ViewportHeight ?? 1056D);

    // A viewport is a bounded continuous layout surface. Legacy ViewportHeight remains a
    // minimum height so existing full-page output does not become clipped.
    internal bool ClipContinuousSurfaceToViewport { get; set; }

    internal int PageNumberOffset { get; set; }
    internal bool IsPublicationSection { get; set; }

    // Compound document adapters request named destinations without adding synthetic links to the source DOM.
    internal string NamedDestinationPrefix { get; set; } = string.Empty;
    internal const string PublicationStartAnchor = "start";
    internal const string PublicationFragmentPrefix = "id:";
    internal IReadOnlyCollection<string>? AdditionalNamedDestinations { get; set; }
    // Null leaves the link to normal URL policy, empty means an unresolved section link.
    internal Func<Uri, string?>? ResolveSectionLink { get; set; }
    internal HtmlComputedStyleEngine.StylesheetSyntaxCache? StylesheetSyntaxCache { get; set; }
    internal HtmlResourcePipeline.ExternalStylesheetCache? ExternalStylesheets { get; set; }
    internal OfficeSvgDrawingReader.SourceCache? SvgSourceCache { get; set; }
    internal HtmlCssPageSettingsResolver.SyntaxCache? PublicationPageRules { get; set; }

    internal void SharePublicationResources() {
        StylesheetSyntaxCache = new HtmlComputedStyleEngine.StylesheetSyntaxCache();
        ExternalStylesheets = new HtmlResourcePipeline.ExternalStylesheetCache();
        SvgSourceCache = new OfficeSvgDrawingReader.SourceCache();
        PublicationPageRules = new HtmlCssPageSettingsResolver.SyntaxCache();
        OperationFontCache = new OfficeFontFaceCollection.OperationFontCache();
    }
    internal OfficeIMO.Drawing.OfficeFontFaceCollection.OperationFontCache? OperationFontCache { get; set; }

    // Only the shared projector may opt the renderer into interpreting its private DOM marker.
    internal bool EnableEditableLayoutRegions { get; set; }

    // Editable conversions read obsolete markup attributes themselves.
    internal bool OmitLegacyMarkupHints { get; set; }

    // Native adapters share their operation admission budget with pre-projection image transformations.
    internal HtmlImportBudget? ImageNormalizationBudget { get; set; }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (!Enum.IsDefined(typeof(HtmlRenderMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        if (!Enum.IsDefined(typeof(HtmlSerializedShadowRoots), SerializedShadowRoots)) {
            throw new ArgumentOutOfRangeException(nameof(SerializedShadowRoots));
        }
        if (CssMediaContextOverride.HasValue
            && CssMediaContextOverride.Value != HtmlCssMediaContext.Screen
            && CssMediaContextOverride.Value != HtmlCssMediaContext.Print) {
            throw new ArgumentOutOfRangeException(nameof(MediaContext));
        }
        ValidatePositive(ViewportWidth, nameof(ViewportWidth));
        if (CssMediaWidthOverride.HasValue) ValidatePositive(CssMediaWidthOverride.Value, nameof(CssMediaWidthOverride));
        if (CssMediaHeightOverride.HasValue) ValidatePositive(CssMediaHeightOverride.Value, nameof(CssMediaHeightOverride));
        if (PrintFitContentWidth.HasValue) ValidatePositive(PrintFitContentWidth.Value, nameof(PrintFitContentWidth));
        if (PrintFitScale.HasValue) ValidatePositive(PrintFitScale.Value, nameof(PrintFitScale));
        if (ViewportHeight.HasValue) {
            ValidatePositive(ViewportHeight.Value, nameof(ViewportHeight));
        }

        ValidatePositive(DefaultFontSize, nameof(DefaultFontSize));
        ValidatePositive(DefaultLineHeight, nameof(DefaultLineHeight));
        if (!Enum.IsDefined(typeof(HtmlRenderUserAgentStyleMode), UserAgentStyles)) {
            throw new ArgumentOutOfRangeException(nameof(UserAgentStyles));
        }
        MediaFeatures.Validate();
        ArgumentException.ThrowIfNullOrWhiteSpace(DefaultFontFamily);

        if (MaxSurfaceWidth <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxSurfaceWidth), "Maximum surface width must be positive.");
        }

        if (MaxSurfaceHeight <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxSurfaceHeight), "Maximum surface height must be positive.");
        }

        if (MaxPages <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxPages), "Maximum page count must be positive.");
        }

        if (MaxProjectedVisuals <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxProjectedVisuals), "Maximum projected visual count must be positive.");
        }

        if (MaxLayoutDepth <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxLayoutDepth), "Maximum layout depth must be positive.");
        }

        if (MaxInputCharacters <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxInputCharacters), "Maximum source HTML character count must be positive.");
        }

        if (MaxHtmlNodes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxHtmlNodes), "Maximum HTML DOM node count must be positive.");
        }

        if (MaxBackgroundImageTiles <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxBackgroundImageTiles), "Maximum background-image tile count must be positive.");
        }

        if (MaxBackgroundImageLayers <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxBackgroundImageLayers), "Maximum background-image layer count must be positive.");
        }

        if (MaxBoxShadowLayers <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxBoxShadowLayers), "Maximum box-shadow layer count must be positive.");
        }

        if (MaxTextShadowLayers <= 0 || MaxTextShadowLayers > 64) {
            throw new ArgumentOutOfRangeException(nameof(MaxTextShadowLayers), "Maximum text-shadow layer count must be between 1 and 64.");
        }
        if (MaxLeaderCharacters <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxLeaderCharacters), "Maximum leader character count must be positive.");
        }

        if (MaxSvgForeignObjectDepth <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxSvgForeignObjectDepth), "Maximum SVG foreign-object nesting depth must be positive.");
        }

        if (MaxSvgForeignObjectHtmlNodes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxSvgForeignObjectHtmlNodes), "Maximum SVG foreign-object HTML node count must be positive.");
        }

        if (MaxFrameDepth <= 0 || MaxFrameDepth > HtmlConversionInputGuard.MaxSrcDocDepth
            || FrameDepth < 0 || FrameDepth > MaxFrameDepth) {
            throw new ArgumentOutOfRangeException(nameof(MaxFrameDepth),
                $"Frame nesting limits must be positive, no greater than {HtmlConversionInputGuard.MaxSrcDocDepth}, and internally consistent.");
        }

        if (MaxGradientStops < 2) {
            throw new ArgumentOutOfRangeException(nameof(MaxGradientStops), "Maximum gradient stop count must be at least two.");
        }
        if (ConicGradientQualitySegments < 12 || ConicGradientQualitySegments > 4096) {
            throw new ArgumentOutOfRangeException(nameof(ConicGradientQualitySegments), "Conic gradient quality must be between 12 and 4096 segments.");
        }
        if (MaxGridTracks <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxGridTracks), "Maximum grid track count must be positive.");
        }
        if (MaxColumns <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxColumns), "Maximum multi-column count must be positive.");
        }
        if (MaxTableRows <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxTableRows), "Maximum table row count must be positive.");
        }
        if (MaxTableColumns <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxTableColumns), "Maximum table column count must be positive.");
        }
        if (MaxCollapsedTableBorderSegments <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxCollapsedTableBorderSegments), "Maximum collapsed table border segment count must be positive.");
        }
        if (MaxLayoutOperations <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxLayoutOperations), "Maximum layout operation count must be positive.");
        }
        if (MaxRunningStringCharacters <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxRunningStringCharacters), "Maximum running-string character count must be positive.");
        }

        if (ResourceTimeout <= TimeSpan.Zero || ResourceTimeout == System.Threading.Timeout.InfiniteTimeSpan) {
            throw new ArgumentOutOfRangeException(nameof(ResourceTimeout), "Resource timeout must be a finite positive duration.");
        }

        if (MaxConcurrentResourceLoads <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxConcurrentResourceLoads), "Maximum concurrent resource loads must be positive.");
        }

        if (MaxResourceBytes <= 0L) {
            throw new ArgumentOutOfRangeException(nameof(MaxResourceBytes), "Maximum resource bytes must be positive.");
        }

        if (MaxTotalResourceBytes <= 0L || MaxTotalResourceBytes < MaxResourceBytes) {
            throw new ArgumentOutOfRangeException(nameof(MaxTotalResourceBytes), "Maximum total resource bytes must be positive and at least the per-resource limit.");
        }

        if (MaxResourceCount <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxResourceCount), "Maximum resource count must be positive.");
        }

        if (MaxResourceRequests <= 0 || MaxResourceRequests < MaxResourceCount) {
            throw new ArgumentOutOfRangeException(nameof(MaxResourceRequests), "Maximum resource requests must be positive and at least the accepted resource count limit.");
        }

        if (MaxStylesheetImportDepth <= 0) {
            throw new ArgumentOutOfRangeException(nameof(MaxStylesheetImportDepth), "Maximum stylesheet import depth must be positive.");
        }

        double surfaceWidth = Mode == HtmlRenderMode.Paged ? PageWidth : ViewportWidth;
        double surfaceHeight = Mode == HtmlRenderMode.Paged ? PageHeight : ViewportHeight ?? 1D;
        if (Margins.Left + Margins.Right >= surfaceWidth || Margins.Top + Margins.Bottom >= surfaceHeight && Mode == HtmlRenderMode.Paged) {
            throw new ArgumentException("Render margins must leave a positive content area.", nameof(Margins));
        }
    }

    private static void ValidatePositive(double value, string parameterName) {
        if (value <= 0D || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new ArgumentOutOfRangeException(parameterName, "HTML render values must be finite positive numbers.");
        }
    }
}
