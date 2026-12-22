namespace OfficeIMO.Markdown;

/// <summary>
/// Options controlling HTML rendering style and asset delivery.
/// </summary>
public delegate string? MarkdownCodeBlockHtmlRenderer(CodeBlock block, MarkdownHtmlExportOptions options);

/// <summary>
/// Options controlling HTML rendering style and asset delivery.
/// </summary>
public delegate string? MarkdownSemanticFencedBlockHtmlRenderer(SemanticFencedBlock block, MarkdownHtmlExportOptions options);

/// <summary>
/// Options controlling HTML rendering style and asset delivery.
/// </summary>
public delegate string? MarkdownTocHtmlRenderer(MarkdownTocOptions tocOptions, IReadOnlyList<TocBlock.Entry> entries, MarkdownHtmlExportOptions options);

/// <summary>
/// Options controlling HTML rendering style and asset delivery.
/// </summary>
public delegate string? MarkdownFootnoteSectionHtmlRenderer(IReadOnlyList<FootnoteDefinitionBlock> footnotes, MarkdownHtmlExportOptions options);

/// <summary>Resolves an explicitly requested external CSS or JavaScript resource for offline rendering.</summary>
public delegate string? MarkdownExternalTextResolver(Uri uri);

/// <summary>
/// Options controlling HTML rendering style and asset delivery.
/// </summary>
/// <remarks>
/// Markdown to HTML reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
/// and <see cref="OfficeOutputOptions.Culture"/> must stay null. HTML is always UTF-8.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownHtmlExportOptions : OfficeOutputOptions {
    private OfficeHtmlDocumentOptions _documentOutput;
    private MarkdownHtmlColorOverrides? _colorOverrides;
    private MarkdownPrismOptions? _prism;
    private MarkdownLoadOptions? _readerOptions;

    /// <summary>Creates options that render a fragment.</summary>
    public MarkdownHtmlExportOptions() : this(new OfficeHtmlDocumentOptions { Shell = OfficeHtmlShell.Fragment }, colorOverrides: null) {
    }

    private MarkdownHtmlExportOptions(OfficeHtmlDocumentOptions documentOutput, MarkdownHtmlColorOverrides? colorOverrides) {
        _documentOutput = documentOutput;
        _colorOverrides = colorOverrides;
    }

    /// <summary>
    /// The HTML around the content: shell, title, language, stylesheet delivery, body class and line ending. New options write a
    /// fragment, because most Markdown HTML goes into a host page; set <see cref="OfficeHtmlDocumentOptions.Shell"/> to
    /// <see cref="OfficeHtmlShell.Document"/> for a complete page. Either way the output carries the styles and scripts the other
    /// settings ask for. Without a title the first level-one heading is used, then
    /// <see cref="OfficeHtmlDocumentOptions.TitleFallback"/>, then the source file name.
    /// </summary>
    public OfficeHtmlDocumentOptions DocumentOutput {
        get => _documentOutput;
        set => _documentOutput = value ?? throw new ArgumentNullException(nameof(value));
    }

    internal Action<OfficeDiagnostic>? DiagnosticSink { get; set; }

    /// <summary>Enables SVG data images for an adapter that only supplies re-serialized trusted drawing scenes.</summary>
    internal bool AllowTrustedSvgDataImages { get; set; }

    /// <summary>
    /// True when a caller-supplied renderer or extension receives parsed blocks or render contexts,
    /// which expose source spans and syntax nodes. Without one, rendering reads only the semantic
    /// model, so a document parsed just to be rendered can skip capturing the syntax tree.
    /// </summary>
    internal bool HasCallerRenderHooks =>
        CodeBlockHtmlRenderer != null
        || SemanticFencedBlockHtmlRenderer != null
        || TocHtmlRenderer != null
        || FootnoteSectionHtmlRenderer != null
        || BlockRenderExtensionsIfAny != null
        || InlineRenderExtensionsIfAny != null
        || SyntaxBlockRenderExtensionsIfAny != null
        || SyntaxInlineRenderExtensionsIfAny != null;

    internal void RecordRawHtmlChange(string original, string rendered, string location, bool sourceTagFilter = false) {
        if (RawHtmlHandling == MarkdownRawHtmlHandling.Allow) {
            if (!(GitHubHtmlTagFilter || sourceTagFilter) || string.Equals(original, OfficeIMO.Markdown.GitHubHtmlTagFilter.Apply(original), StringComparison.Ordinal)) return;
        } else if (string.Equals(original, rendered, StringComparison.Ordinal)) return;
        bool asText = RawHtmlHandling is MarkdownRawHtmlHandling.Escape or MarkdownRawHtmlHandling.Allow;
        DiagnosticSink?.Invoke(new OfficeDiagnostic(
            asText ? OfficeDiagnosticCodes.HtmlBlockAsText : OfficeDiagnosticCodes.ContentOmitted,
            OfficeDiagnosticSeverity.Warning,
            asText ? "Raw HTML was escaped as literal text." : "Raw HTML content was removed by the output policy.",
            location, "Markdown", asText ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.Omission));
    }

    /// <summary>
    /// Creates a fragment-oriented HTML rendering profile for GitHub Flavored Markdown comparison/output.
    /// This enables cmark-gfm-style task-list HTML, footnote HTML, table alignment attributes, and the GFM raw HTML tag filter while
    /// leaving raw HTML otherwise allowed. Use a stricter <see cref="MarkdownRawHtmlHandling"/> value for untrusted hosts.
    /// </summary>
    public static MarkdownHtmlExportOptions CreateGitHubFlavoredMarkdownProfile() {
        return new MarkdownHtmlExportOptions {
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
            Style = OfficeHtmlStyle.Plain,
            ArticleClass = null,
            GitHubTaskListHtml = true,
            GitHubFootnoteHtml = true,
            GitHubHtmlTagFilter = true,
            GitHubTableAlignmentHtml = true,
            HeadingIdentifierStyle = MarkdownHeadingIdentifierStyle.GitHub,
            RawHtmlHandling = MarkdownRawHtmlHandling.Allow,
            NormalizeUrlHostsToIdn = false,
            EscapeNonAsciiText = false
        };
    }

    /// <summary>Built-in style preset. Defaults to unstyled <see cref="OfficeHtmlStyle.Plain"/> output.</summary>
    public OfficeHtmlStyle Style { get; set; } = OfficeHtmlStyle.Plain;
    /// <summary>Connectivity mode for external assets (CDNs). Default: <see cref="MarkdownAssetMode.Online"/>.</summary>
    public MarkdownAssetMode AssetMode { get; set; } = MarkdownAssetMode.Online;
    /// <summary>Additional CSS URLs to include (link or inline depending on <see cref="MarkdownAssetMode"/>).</summary>
    public IList<string> AdditionalCssHrefs => _additionalCssHrefs ??= new List<string>();
    private List<string>? _additionalCssHrefs;
    /// <summary>The entries of <see cref="AdditionalCssHrefs"/>, or <see langword="null"/> when there are none.</summary>
    internal List<string>? AdditionalCssHrefsIfAny => _additionalCssHrefs is { Count: > 0 } ? _additionalCssHrefs : null;
    /// <summary>Additional JS URLs to include (script src or inline depending on <see cref="MarkdownAssetMode"/>).</summary>
    public IList<string> AdditionalJsHrefs => _additionalJsHrefs ??= new List<string>();
    private List<string>? _additionalJsHrefs;
    /// <summary>The entries of <see cref="AdditionalJsHrefs"/>, or <see langword="null"/> when there are none.</summary>
    internal List<string>? AdditionalJsHrefsIfAny => _additionalJsHrefs is { Count: > 0 } ? _additionalJsHrefs : null;
    /// <summary>
    /// Optional caller-owned resolver used to inline HTTP or HTTPS CSS and JavaScript in offline mode.
    /// OfficeIMO never performs hidden synchronous network requests; return <see langword="null"/> to omit a resource.
    /// </summary>
    public MarkdownExternalTextResolver? ExternalTextResolver { get; set; }
    /// <summary>
    /// CSS class of the &lt;article&gt; element around the content, or null for no such element. Default: "markdown-body", which the
    /// built-in stylesheets select. <see cref="OfficeHtmlDocumentOptions.BodyClass"/> sets the class of the page's body element.
    /// </summary>
    public string? ArticleClass { get; set; } = "markdown-body";
    /// <summary>
    /// When <c>true</c>, headings render automatic <c>id</c> attributes. Default: <c>true</c> to preserve
    /// OfficeIMO's existing HTML output behavior.
    /// </summary>
    public bool AutoHeadingIdentifiers { get; set; } = true;
    /// <summary>
    /// Controls the slug algorithm used for automatic heading identifiers.
    /// </summary>
    public MarkdownHeadingIdentifierStyle HeadingIdentifierStyle { get; set; } = MarkdownHeadingIdentifierStyle.OfficeIMO;
    /// <summary>Include per-heading anchor links (e.g. '#') in HTML rendering. Default: false.</summary>
    public bool IncludeAnchorLinks { get; set; } = false;
    /// <summary>When true, show a small anchor icon next to headings (on hover by default).</summary>
    public bool ShowAnchorIcons { get; set; } = false;
    /// <summary>Glyph or text for the anchor icon (e.g., "🔗", "¶"). Default: "🔗".</summary>
    public string AnchorIcon { get; set; } = "🔗";
    /// <summary>When true, clicking the anchor icon copies a deep link to the clipboard.</summary>
    public bool CopyHeadingLinkOnClick { get; set; } = false;
    /// <summary>Render small "Back to top" links for headings at or below the given level. 1=MarkdownH1, 2=MarkdownH2, etc. Set to false to disable.</summary>
    public bool BackToTopLinks { get; set; } = false;
    /// <summary>Heading level threshold for BackToTopLinks. Default: 2 (MarkdownH2+).</summary>
    public int BackToTopMinLevel { get; set; } = 2;
    /// <summary>Text for the back-to-top link.</summary>
    public string BackToTopText { get; set; } = "Back to top";
    /// <summary>When true, writes a small theme toggle control if <see cref="Style"/> supports it. Default: false.</summary>
    public bool ThemeToggle { get; set; } = false;
    /// <summary>Whether Prism assets are written to the HTML or only listed for the host. Default: <see cref="MarkdownAssetOutputMode.Include"/>.</summary>
    public MarkdownAssetOutputMode AssetOutputMode { get; set; } = MarkdownAssetOutputMode.Include;
    /// <summary>Prism highlighting settings. Highlighting is off until <see cref="MarkdownPrismOptions.Enabled"/> is set.</summary>
    public MarkdownPrismOptions Prism {
        get => _prism ??= new MarkdownPrismOptions();
        set => _prism = value ?? throw new ArgumentNullException(nameof(value));
    }
    /// <summary>The Prism settings when highlighting is on; avoids creating the defaults.</summary>
    internal MarkdownPrismOptions? EnabledPrism => _prism is { Enabled: true } ? _prism : null;
    /// <summary>
    /// Optional callback that can replace HTML emitted for individual code blocks.
    /// Returning <see langword="null"/> falls back to the default <c>&lt;pre&gt;&lt;code&gt;</c> rendering.
    /// </summary>
    public MarkdownCodeBlockHtmlRenderer? CodeBlockHtmlRenderer { get; set; }
    /// <summary>
    /// Optional callback that can replace HTML emitted for semantic fenced blocks.
    /// Returning <see langword="null"/> falls back to standard fenced-code presentation.
    /// </summary>
    public MarkdownSemanticFencedBlockHtmlRenderer? SemanticFencedBlockHtmlRenderer { get; set; }
    /// <summary>
    /// Optional callback that can replace HTML emitted for realized TOC placeholders.
    /// Returning <see langword="null"/> falls back to the built-in enhanced TOC rendering.
    /// </summary>
    public MarkdownTocHtmlRenderer? TocHtmlRenderer { get; set; }
    /// <summary>
    /// Optional callback that can replace HTML emitted for the aggregated footnote section.
    /// Returning <see langword="null"/> falls back to the built-in section/ordered-list rendering.
    /// </summary>
    public MarkdownFootnoteSectionHtmlRenderer? FootnoteSectionHtmlRenderer { get; set; }
    /// <summary>
    /// When <c>true</c>, task lists render using GitHub/cmark-gfm style HTML without OfficeIMO task-list CSS classes.
    /// Default: <c>false</c>.
    /// </summary>
    public bool GitHubTaskListHtml { get; set; } = false;
    /// <summary>
    /// When <c>true</c>, footnote references and sections render using GitHub/cmark-gfm style ids, data attributes,
    /// numbering by reference order, and omission of undefined/unused footnotes. Default: <c>false</c>.
    /// </summary>
    public bool GitHubFootnoteHtml { get; set; } = false;
    /// <summary>
    /// When <c>true</c>, raw HTML rendering applies cmark-gfm's tag filter by escaping the leading
    /// <c>&lt;</c> on dangerous raw HTML tags such as <c>script</c>, <c>style</c>, <c>textarea</c>, and <c>xmp</c>.
    /// Default: <c>false</c>.
    /// </summary>
    public bool GitHubHtmlTagFilter { get; set; } = false;
    /// <summary>
    /// When <c>true</c>, table column alignment renders as cmark-gfm's <c>align</c> attribute on <c>th</c> and
    /// <c>td</c> instead of a <c>text-align</c> style declaration. Default: <c>false</c>.
    /// </summary>
    public bool GitHubTableAlignmentHtml { get; set; } = false;
    /// <summary>
    /// When <c>true</c>, non-ASCII authority host labels in rendered URL attributes are normalized to IDNA.
    /// Disable this for cmark-gfm-style output, which percent-encodes those host characters instead.
    /// </summary>
    public bool NormalizeUrlHostsToIdn { get; set; } = true;
    /// <summary>
    /// When <c>true</c>, rendered URL attributes percent-encode the ASCII tilde character (<c>~</c>).
    /// Default: <c>false</c>; enable for Markdig-compatible URL attribute output.
    /// </summary>
    public bool PercentEncodeTildeInUrlAttributes { get; set; } = false;
    /// <summary>
    /// When <c>true</c>, HTML text rendering uses the historical .NET encoder behavior that may emit numeric
    /// character references for non-ASCII text. Set to <c>false</c> for Markdig/cmark-style output that keeps
    /// non-ASCII text literal while still escaping HTML-sensitive characters such as <c>&amp;</c>, <c>&lt;</c>,
    /// <c>&gt;</c>, quotes, and apostrophes.
    /// </summary>
    public bool EscapeNonAsciiText { get; set; } = true;
    /// <summary>
    /// Optional block render extensions that can override HTML emitted for specific block types.
    /// Later registrations win when block types overlap.
    /// </summary>
    public IList<MarkdownBlockHtmlRenderExtension> BlockRenderExtensions => _blockRenderExtensions ??= new List<MarkdownBlockHtmlRenderExtension>();
    private List<MarkdownBlockHtmlRenderExtension>? _blockRenderExtensions;
    /// <summary>The entries of <see cref="BlockRenderExtensions"/>, or <see langword="null"/> when there are none.</summary>
    internal List<MarkdownBlockHtmlRenderExtension>? BlockRenderExtensionsIfAny => _blockRenderExtensions is { Count: > 0 } ? _blockRenderExtensions : null;
    /// <summary>
    /// Optional inline render extensions that can override HTML emitted for specific inline types.
    /// Later registrations win when inline types overlap.
    /// </summary>
    public IList<MarkdownInlineHtmlRenderExtension> InlineRenderExtensions => _inlineRenderExtensions ??= new List<MarkdownInlineHtmlRenderExtension>();
    private List<MarkdownInlineHtmlRenderExtension>? _inlineRenderExtensions;
    /// <summary>The entries of <see cref="InlineRenderExtensions"/>, or <see langword="null"/> when there are none.</summary>
    internal List<MarkdownInlineHtmlRenderExtension>? InlineRenderExtensionsIfAny => _inlineRenderExtensions is { Count: > 0 } ? _inlineRenderExtensions : null;
    /// <summary>
    /// Optional block render extensions that can override HTML emitted for parsed blocks with specific final syntax kinds.
    /// Later registrations win when syntax kinds overlap. These extensions run before type-based block extensions.
    /// </summary>
    public IList<MarkdownSyntaxBlockHtmlRenderExtension> SyntaxBlockRenderExtensions => _syntaxBlockRenderExtensions ??= new List<MarkdownSyntaxBlockHtmlRenderExtension>();
    private List<MarkdownSyntaxBlockHtmlRenderExtension>? _syntaxBlockRenderExtensions;
    /// <summary>The entries of <see cref="SyntaxBlockRenderExtensions"/>, or <see langword="null"/> when there are none.</summary>
    internal List<MarkdownSyntaxBlockHtmlRenderExtension>? SyntaxBlockRenderExtensionsIfAny => _syntaxBlockRenderExtensions is { Count: > 0 } ? _syntaxBlockRenderExtensions : null;
    /// <summary>
    /// Optional inline render extensions that can override HTML emitted for parsed inlines with specific final syntax kinds.
    /// Later registrations win when syntax kinds overlap. These extensions run before type-based inline extensions.
    /// </summary>
    public IList<MarkdownSyntaxInlineHtmlRenderExtension> SyntaxInlineRenderExtensions => _syntaxInlineRenderExtensions ??= new List<MarkdownSyntaxInlineHtmlRenderExtension>();
    private List<MarkdownSyntaxInlineHtmlRenderExtension>? _syntaxInlineRenderExtensions;
    /// <summary>The entries of <see cref="SyntaxInlineRenderExtensions"/>, or <see langword="null"/> when there are none.</summary>
    internal List<MarkdownSyntaxInlineHtmlRenderExtension>? SyntaxInlineRenderExtensionsIfAny => _syntaxInlineRenderExtensions is { Count: > 0 } ? _syntaxInlineRenderExtensions : null;
    /// <summary>Prefix selectors in emitted CSS with this scope selector to avoid collisions. Default: "article.markdown-body".</summary>
    public string? CssScopeSelector { get; set; } = DefaultCssScopeSelector;
    internal const string DefaultCssScopeSelector = "article.markdown-body";

    /// <summary>
    /// Controls how raw HTML blocks and inline fragments are emitted. Default: <see cref="MarkdownRawHtmlHandling.Allow"/>.
    /// For untrusted chat scenarios, prefer <see cref="MarkdownRawHtmlHandling.Strip"/> or <see cref="MarkdownRawHtmlHandling.Escape"/>.
    /// </summary>
    public MarkdownRawHtmlHandling RawHtmlHandling { get; set; } = MarkdownRawHtmlHandling.Allow;

    /// <summary>
    /// When true, external HTTP(S) links are rendered with <c>target="_blank"</c>.
    /// Default: false.
    /// </summary>
    public bool ExternalLinksTargetBlank { get; set; } = false;

    /// <summary>
    /// Optional <c>rel</c> attribute value to apply to external HTTP(S) links.
    /// Common safe value: <c>noopener noreferrer</c>.
    /// Default: empty (no rel attribute added).
    /// </summary>
    public string ExternalLinksRel { get; set; } = string.Empty;

    /// <summary>
    /// Optional <c>referrerpolicy</c> value to apply to external HTTP(S) links.
    /// Common privacy value: <c>no-referrer</c>.
    /// Default: empty (no referrerpolicy attribute added).
    /// </summary>
    public string ExternalLinksReferrerPolicy { get; set; } = string.Empty;

    /// <summary>
    /// Optional base URI used for origin-based restrictions during HTML rendering.
    /// When set and <see cref="RestrictHttpLinksToBaseOrigin"/>/<see cref="RestrictHttpImagesToBaseOrigin"/> are enabled,
    /// absolute HTTP(S) links/images that are cross-origin are suppressed.
    /// Default: null.
    /// </summary>
    public Uri? BaseUri { get; set; }

    /// <summary>
    /// When true and <see cref="BaseUri"/> is an absolute HTTP(S) URI, suppresses cross-origin absolute HTTP(S) links.
    /// Relative links and non-HTTP schemes (e.g., mailto) are not affected.
    /// Default: false.
    /// </summary>
    public bool RestrictHttpLinksToBaseOrigin { get; set; } = false;

    /// <summary>
    /// When true and <see cref="BaseUri"/> is an absolute HTTP(S) URI, suppresses cross-origin absolute HTTP(S) images.
    /// Relative image URLs are not affected.
    /// Default: false.
    /// </summary>
    public bool RestrictHttpImagesToBaseOrigin { get; set; } = false;

    /// <summary>
    /// When true, suppresses absolute external HTTP(S) images regardless of <see cref="BaseUri"/>.
    /// Useful for privacy-sensitive/untrusted content. Default: false.
    /// </summary>
    public bool BlockExternalHttpImages { get; set; } = false;

    /// <summary>
    /// When true, emits <c>loading="lazy"</c> on rendered <c>&lt;img&gt;</c> tags. Default: false.
    /// </summary>
    public bool ImagesLoadingLazy { get; set; } = false;

    /// <summary>
    /// When true, emits <c>decoding="async"</c> on rendered <c>&lt;img&gt;</c> tags. Default: false.
    /// </summary>
    public bool ImagesDecodingAsync { get; set; } = false;

    /// <summary>
    /// Optional <c>referrerpolicy</c> value to apply to rendered <c>&lt;img&gt;</c> tags.
    /// Common privacy value: <c>no-referrer</c>. Default: empty (no referrerpolicy attribute added).
    /// </summary>
    public string ImagesReferrerPolicy { get; set; } = string.Empty;

    /// <summary>
    /// Optional allowlist of host patterns for absolute HTTP(S) links during HTML rendering.
    /// When non-empty, absolute HTTP(S) links are suppressed unless their host matches an entry.
    /// Supported patterns:
    /// - <c>example.com</c>: exact host match
    /// - <c>.example.com</c>: example.com and any subdomain
    /// - <c>*.example.com</c>: any subdomain only (not the apex)
    /// Default: empty (allow all hosts).
    /// </summary>
    public IList<string> AllowedHttpLinkHosts => _allowedHttpLinkHosts ??= new List<string>();
    private List<string>? _allowedHttpLinkHosts;
    /// <summary>The entries of <see cref="AllowedHttpLinkHosts"/>, or <see langword="null"/> when there are none.</summary>
    internal List<string>? AllowedHttpLinkHostsIfAny => _allowedHttpLinkHosts is { Count: > 0 } ? _allowedHttpLinkHosts : null;

    /// <summary>
    /// Additional URL schemes permitted for rendered hyperlinks beyond the built-in
    /// <c>http</c>, <c>https</c>, <c>mailto</c>, <c>tel</c>, <c>ftp</c>,
    /// and <c>urn</c> schemes.
    /// Keep this list empty for untrusted Markdown. Add only application-specific
    /// schemes whose protocol handlers are safe for the rendering host.
    /// </summary>
    public IList<string> AdditionalAllowedLinkSchemes => _additionalAllowedLinkSchemes ??= new List<string>();
    private List<string>? _additionalAllowedLinkSchemes;
    /// <summary>The entries of <see cref="AdditionalAllowedLinkSchemes"/>, or <see langword="null"/> when there are none.</summary>
    internal List<string>? AdditionalAllowedLinkSchemesIfAny => _additionalAllowedLinkSchemes is { Count: > 0 } ? _additionalAllowedLinkSchemes : null;

    /// <summary>
    /// Optional allowlist of host patterns for absolute HTTP(S) images during HTML rendering.
    /// When non-empty, absolute HTTP(S) images are suppressed unless their host matches an entry.
    /// Pattern rules match <see cref="AllowedHttpLinkHosts"/>.
    /// Default: empty (allow all hosts).
    /// </summary>
    public IList<string> AllowedHttpImageHosts => _allowedHttpImageHosts ??= new List<string>();
    private List<string>? _allowedHttpImageHosts;
    /// <summary>The entries of <see cref="AllowedHttpImageHosts"/>, or <see langword="null"/> when there are none.</summary>
    internal List<string>? AllowedHttpImageHostsIfAny => _allowedHttpImageHosts is { Count: > 0 } ? _allowedHttpImageHosts : null;

    /// <summary>
    /// Visual theme shared with the PDF and Word exports. Null keeps the stylesheet of <see cref="Style"/> alone;
    /// <see cref="MarkdownVisualTheme.Default()"/> is the theme those exports use by default.
    /// </summary>
    public MarkdownVisualTheme? Theme { get; set; }

    /// <summary>Parser settings used by conversions that start from Markdown source. An already parsed document is not parsed again.</summary>
    public MarkdownLoadOptions ReaderOptions {
        get => _readerOptions ??= new MarkdownLoadOptions();
        set => _readerOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>The parser settings the caller assigned or read, or null when these options never had any.</summary>
    internal MarkdownLoadOptions? AssignedReaderOptions => _readerOptions;

    /// <summary>The color overrides the caller assigned or read, or null when these options never had any.</summary>
    internal MarkdownHtmlColorOverrides? AssignedColorOverrides => _colorOverrides;

    /// <summary>
    /// Optional additional color overrides for links, headings, and TOC.
    /// Values set here override colors derived from <see cref="Theme"/>.
    /// </summary>
    public MarkdownHtmlColorOverrides ColorOverrides {
        get => _colorOverrides ??= new MarkdownHtmlColorOverrides();
        set => _colorOverrides = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy. Callbacks and render extensions are shared.</summary>
    public MarkdownHtmlExportOptions Clone() => (MarkdownHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = new MarkdownHtmlExportOptions(_documentOutput.Clone(), _colorOverrides?.Clone()) {
            DiagnosticSink = DiagnosticSink,
            Style = Style,
            AssetMode = AssetMode,
            ExternalTextResolver = ExternalTextResolver,
            ArticleClass = ArticleClass,
            AutoHeadingIdentifiers = AutoHeadingIdentifiers,
            HeadingIdentifierStyle = HeadingIdentifierStyle,
            IncludeAnchorLinks = IncludeAnchorLinks,
            ShowAnchorIcons = ShowAnchorIcons,
            AnchorIcon = AnchorIcon,
            CopyHeadingLinkOnClick = CopyHeadingLinkOnClick,
            BackToTopLinks = BackToTopLinks,
            BackToTopMinLevel = BackToTopMinLevel,
            BackToTopText = BackToTopText,
            ThemeToggle = ThemeToggle,
            AssetOutputMode = AssetOutputMode,
            _prism = _prism?.Clone(),
            CodeBlockHtmlRenderer = CodeBlockHtmlRenderer,
            SemanticFencedBlockHtmlRenderer = SemanticFencedBlockHtmlRenderer,
            TocHtmlRenderer = TocHtmlRenderer,
            FootnoteSectionHtmlRenderer = FootnoteSectionHtmlRenderer,
            GitHubTaskListHtml = GitHubTaskListHtml,
            GitHubFootnoteHtml = GitHubFootnoteHtml,
            GitHubHtmlTagFilter = GitHubHtmlTagFilter,
            GitHubTableAlignmentHtml = GitHubTableAlignmentHtml,
            NormalizeUrlHostsToIdn = NormalizeUrlHostsToIdn,
            PercentEncodeTildeInUrlAttributes = PercentEncodeTildeInUrlAttributes,
            EscapeNonAsciiText = EscapeNonAsciiText,
            CssScopeSelector = CssScopeSelector,
            RawHtmlHandling = RawHtmlHandling,
            ExternalLinksTargetBlank = ExternalLinksTargetBlank,
            ExternalLinksRel = ExternalLinksRel,
            ExternalLinksReferrerPolicy = ExternalLinksReferrerPolicy,
            BaseUri = BaseUri,
            RestrictHttpLinksToBaseOrigin = RestrictHttpLinksToBaseOrigin,
            RestrictHttpImagesToBaseOrigin = RestrictHttpImagesToBaseOrigin,
            BlockExternalHttpImages = BlockExternalHttpImages,
            AllowTrustedSvgDataImages = AllowTrustedSvgDataImages,
            ImagesLoadingLazy = ImagesLoadingLazy,
            ImagesDecodingAsync = ImagesDecodingAsync,
            ImagesReferrerPolicy = ImagesReferrerPolicy,
            Theme = Theme?.Clone(),
            _readerOptions = _readerOptions?.Clone()
        };
        clone._additionalCssHrefs = CopyIfAny(_additionalCssHrefs);
        clone._additionalJsHrefs = CopyIfAny(_additionalJsHrefs);
        clone._blockRenderExtensions = CopyIfAny(_blockRenderExtensions);
        clone._inlineRenderExtensions = CopyIfAny(_inlineRenderExtensions);
        clone._syntaxBlockRenderExtensions = CopyIfAny(_syntaxBlockRenderExtensions);
        clone._syntaxInlineRenderExtensions = CopyIfAny(_syntaxInlineRenderExtensions);
        clone._allowedHttpLinkHosts = CopyIfAny(_allowedHttpLinkHosts);
        clone._additionalAllowedLinkSchemes = CopyIfAny(_additionalAllowedLinkSchemes);
        clone._allowedHttpImageHosts = CopyIfAny(_allowedHttpImageHosts);
        CopyOutputOptionsTo(clone);
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown to HTML");
        if (Progress != null) throw new ArgumentException("Markdown to HTML reports no progress, so Progress must stay null.", nameof(Progress));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(Style)) throw new ArgumentOutOfRangeException(nameof(Style));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(AssetMode)) throw new ArgumentOutOfRangeException(nameof(AssetMode));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(AssetOutputMode)) throw new ArgumentOutOfRangeException(nameof(AssetOutputMode));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(HeadingIdentifierStyle)) throw new ArgumentOutOfRangeException(nameof(HeadingIdentifierStyle));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(RawHtmlHandling)) throw new ArgumentOutOfRangeException(nameof(RawHtmlHandling));
        if (BackToTopMinLevel < 1) throw new ArgumentOutOfRangeException(nameof(BackToTopMinLevel), "The back-to-top heading level must be positive.");
        _documentOutput.Validate();
    }

    /// <summary>The validated copy an entry point works on. <paramref name="path"/> is the HTML file of a path save.</summary>
    internal static MarkdownHtmlExportOptions CreateEffective(MarkdownHtmlExportOptions? options, string? path = null) {
        MarkdownHtmlExportOptions effective = options?.Clone() ?? new MarkdownHtmlExportOptions();
        effective._isOperationCopy = true;
        effective.Validate();
        OfficeHtmlStylesheetFile.Bind(effective._documentOutput, path, effective.FileConflict);
        return effective;
    }

    /// <summary>
    /// The validated options of a conversion to text. The caller's own instance is used when it holds no callbacks;
    /// otherwise this is the copy <see cref="CreateEffective"/> makes. Custom blocks and inlines get <see cref="ForCustomRenderer"/>.
    /// </summary>
    internal static MarkdownHtmlExportOptions CreateForText(MarkdownHtmlExportOptions? options) {
        if (options == null || options.HasCallbacks) return CreateEffective(options);
        options.Validate();
        OfficeHtmlStylesheetFile.Bind(options._documentOutput, null, options.FileConflict);
        return options;
    }

    /// <summary>The options a block or inline from outside this library may see: never the caller's own instance.</summary>
    internal MarkdownHtmlExportOptions ForCustomRenderer() => _isOperationCopy ? this : CreateEffective(this);

    // Set on the copy made for one conversion. A clone of that copy belongs to whoever made it, so it isn't carried over.
    private bool _isOperationCopy;

    // Reports and the loss policy count as callbacks: collecting diagnostics attaches a sink to the options.
    private bool HasCallbacks =>
        OnReport != null || LossPolicy == OfficeLossPolicy.Fail || DiagnosticSink != null || ExternalTextResolver != null
        || CodeBlockHtmlRenderer != null || SemanticFencedBlockHtmlRenderer != null || TocHtmlRenderer != null || FootnoteSectionHtmlRenderer != null
        || _blockRenderExtensions is { Count: > 0 } || _inlineRenderExtensions is { Count: > 0 }
        || _syntaxBlockRenderExtensions is { Count: > 0 } || _syntaxInlineRenderExtensions is { Count: > 0 };

    private static List<T>? CopyIfAny<T>(List<T>? source) => source is { Count: > 0 } ? new List<T>(source) : null;
}
