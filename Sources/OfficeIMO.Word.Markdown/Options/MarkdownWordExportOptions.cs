using OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown;

/// <summary>Options for converting Markdown to a Word document, or adding it to one with <c>AddMarkdown</c>.</summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed partial class MarkdownWordExportOptions : OfficeOutputOptions {
    private MarkdownVisualTheme? _theme;
    private MarkdownLoadOptions? _readerOptions;
    private OfficeImageSourcePolicy _imageSources = new();
    private WordMarkdownImageLayoutOptions _imageLayout = new();

    /// <summary>Optional template file copied into the new document. The file is never changed or associated with the result.</summary>
    /// <remarks>To add Markdown to a document that is already open, call <c>AddMarkdown</c> on it instead.</remarks>
    public string? TemplatePath { get; set; }

    /// <summary>Tag of the content control that marks where the Markdown goes in the template or target document.</summary>
    public string? ContentControlTag { get; set; }

    /// <summary>Alias of the content control that marks where the Markdown goes in the template or target document.</summary>
    public string? ContentControlAlias { get; set; }

    /// <summary>Bookmark that marks where the Markdown goes in the template or target document.</summary>
    public string? BookmarkName { get; set; }

    /// <summary>Removes the selected placeholder after the Markdown is inserted.</summary>
    public bool ReplacePlaceholder { get; set; } = true;

    /// <summary>
    /// Shared Markdown visual theme, the one Markdown HTML and PDF exports use. Null, the default, writes plain content that
    /// relies on the document's own styles; <see cref="MarkdownVisualTheme.Default"/> gives the built-in Word-like look.
    /// </summary>
    public MarkdownVisualTheme? Theme {
        get => _theme?.Clone();
        set => _theme = value?.Clone();
    }

    /// <summary>Optional font family applied to created runs.</summary>
    public string? FontFamily { get; set; }

    /// <summary>
    /// Paragraph style, by identifier or name, for Markdown paragraphs outside lists. With
    /// <see cref="PreferDocumentStyles"/>, paragraphs in a block quote use the document's quote style instead when it has one.
    /// </summary>
    /// <remarks>
    /// The style must be a paragraph style the target document or template defines, or an OfficeIMO built-in
    /// paragraph style, which is added to the document when used. Otherwise conversion throws
    /// <see cref="InvalidOperationException"/> before the document is changed.
    /// </remarks>
    public string? DefaultParagraphStyleId { get; set; }

    /// <summary>
    /// Prefers the target document's own styles: block quotes use the document's quote style, which replaces the
    /// direct indent of the first quote level, when the document defines one.
    /// </summary>
    /// <remarks>
    /// Built-in heading and quote styles always resolve through their built-in names, so a localized template's
    /// <c>Titre1</c> or <c>Citation</c> is reused instead of adding an English duplicate.
    /// </remarks>
    public bool PreferDocumentStyles { get; set; }

    /// <summary>Optional base URI or folder for relative links and images. Null uses the folder of the Markdown source file.</summary>
    public string? BaseUri { get; set; }

    /// <summary>Maximum nested block depth. Default: 64.</summary>
    public int MaxNestingDepth { get; set; } = 64;

    /// <summary>Optional page size for the document.</summary>
    public WordPaperSize? DefaultPageSize { get; set; }

    /// <summary>Optional page orientation for the document.</summary>
    public OfficePageOrientation? DefaultOrientation { get; set; }

    /// <summary>
    /// Which images are read and how large they may be. Data URI images are embedded by default; local files and remote images
    /// need <see cref="OfficeImageSourcePolicy.IncludeLocalFiles"/> and <see cref="OfficeImageSourcePolicy.IncludeRemoteImages"/>.
    /// With no <see cref="OfficeImageSourcePolicy.AllowedDirectories"/>, allowed local images may come from any folder.
    /// </summary>
    public OfficeImageSourcePolicy ImageSources {
        get => _imageSources;
        set => _imageSources = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Writes a link in place of a remote image that is not retrieved. Default: true.</summary>
    public bool FallbackRemoteImagesToHyperlinks { get; set; } = true;

    /// <summary>Image sizing and fitting.</summary>
    public WordMarkdownImageLayoutOptions ImageLayout {
        get => _imageLayout;
        set => _imageLayout = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Optional callback that receives the sizing decision for each image.</summary>
    public Action<WordMarkdownImageLayoutDiagnostic>? OnImageLayoutDiagnostic { get; set; }

    /// <summary>
    /// When enabled, isolated single-line <c>Label: value</c> content is kept as
    /// narrative paragraphs while grouped definition-list blocks remain structured.
    /// </summary>
    public bool PreferNarrativeSingleLineDefinitions { get; set; }

    /// <summary>Markdown reader settings for calls that parse the source text. Defaults to the OfficeIMO reader profile.</summary>
    public MarkdownLoadOptions ReaderOptions {
        get => _readerOptions ??= new MarkdownLoadOptions();
        set => _readerOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Writes front matter as visible content. Null, the default, writes it in a new document and leaves it out when the
    /// Markdown goes into a template or an open document.
    /// </summary>
    public bool? IncludeFrontMatter { get; set; }

    /// <summary>Creates an independent copy. Callbacks are shared.</summary>
    public MarkdownWordExportOptions Clone() => (MarkdownWordExportOptions)CloneCore();

    /// <summary>
    /// Creates the Markdown reader options for a Word conversion, including the
    /// Word semantic fenced-block extensions and this instance's base URI settings.
    /// </summary>
    public MarkdownLoadOptions CreateReaderOptions() {
        MarkdownLoadOptions effective = _readerOptions?.Clone() ?? new MarkdownLoadOptions();
        if (string.IsNullOrWhiteSpace(effective.BaseUri)) effective.BaseUri = BaseUri;
        if (PreferNarrativeSingleLineDefinitions) effective.PreferNarrativeSingleLineDefinitions = true;
        WordMarkdownSemanticBlocks.ConfigureReaderOptions(effective);
        return effective;
    }

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new MarkdownWordExportOptions {
            TemplatePath = TemplatePath,
            ContentControlTag = ContentControlTag,
            ContentControlAlias = ContentControlAlias,
            BookmarkName = BookmarkName,
            ReplacePlaceholder = ReplacePlaceholder,
            Theme = _theme,
            FontFamily = FontFamily,
            DefaultParagraphStyleId = DefaultParagraphStyleId,
            PreferDocumentStyles = PreferDocumentStyles,
            BaseUri = BaseUri,
            MaxNestingDepth = MaxNestingDepth,
            DefaultPageSize = DefaultPageSize,
            DefaultOrientation = DefaultOrientation,
            ImageSources = _imageSources.Clone(),
            FallbackRemoteImagesToHyperlinks = FallbackRemoteImagesToHyperlinks,
            ImageLayout = _imageLayout.Clone(),
            OnImageLayoutDiagnostic = OnImageLayoutDiagnostic,
            PreferNarrativeSingleLineDefinitions = PreferNarrativeSingleLineDefinitions,
            IncludeFrontMatter = IncludeFrontMatter,
            RawHtmlRenderer = RawHtmlRenderer,
            RawHtmlParser = RawHtmlParser,
            DiagnosticSink = DiagnosticSink,
            SourceDirectory = SourceDirectory,
            _readerOptions = _readerOptions?.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown to Word");
        if (Progress != null) throw new ArgumentException("Markdown to Word reports no progress, so Progress must stay null.", nameof(Progress));
        if (MaxNestingDepth < 1) throw new ArgumentOutOfRangeException(nameof(MaxNestingDepth), "The nesting limit must be positive.");
        _imageSources.Validate();
        _imageLayout.Validate();
    }

    /// <summary>The validated copy an entry point works on.</summary>
    internal static MarkdownWordExportOptions CreateEffective(MarkdownWordExportOptions? options) {
        MarkdownWordExportOptions effective = options?.Clone() ?? new MarkdownWordExportOptions();
        effective.Validate();
        return effective;
    }

    /// <summary>The caller's reader options, or null when the caller never set or read them.</summary>
    internal MarkdownLoadOptions? AssignedReaderOptions => _readerOptions;

    internal Func<string, WordDocument, Action<WordMarkdownConversionDiagnostic>?, bool>? RawHtmlRenderer { get; set; }
    internal Func<string, Action<WordMarkdownConversionDiagnostic>?, MarkdownDocument?>? RawHtmlParser { get; set; }
    internal Action<WordMarkdownConversionDiagnostic>? DiagnosticSink { get; set; }

    /// <summary>Directory of the Markdown source file, used to resolve relative image paths when <see cref="BaseUri"/> is not set.</summary>
    internal string? SourceDirectory { get; set; }

    /// <summary>Heading slug to Word bookmark name map for the conversion in progress.</summary>
    internal Dictionary<string, string>? HeadingBookmarks { get; set; }

    /// <summary>The conversion in progress writes into a template or a document the caller already has.</summary>
    internal bool IntoExistingContent { get; set; }

    internal MarkdownVisualTheme? ThemeSnapshot => _theme?.Clone();

    internal string? ResolvedDefaultParagraphStyleId { get; private set; }
    internal string? ResolvedQuoteStyleId { get; private set; }

    /// <summary>Records an approximated or skipped source construct in the conversion report.</summary>
    internal void Warn(string message) => DiagnosticSink?.Invoke(new WordMarkdownConversionDiagnostic(
        "markdown-to-word-warning", message, OfficeConversionLossKind.Approximation));

    /// <summary>Resolves the document styles these options name, before the conversion changes the document.</summary>
    internal void ResolveDocumentStyles(WordDocument document) {
        ResolvedDefaultParagraphStyleId = null;
        ResolvedQuoteStyleId = PreferDocumentStyles ? document.FindBuiltInStyleId("Quote") : null;
        if (string.IsNullOrWhiteSpace(DefaultParagraphStyleId)) return;
        ResolvedDefaultParagraphStyleId = document.Styles.ResolveParagraphStyleForContent(DefaultParagraphStyleId!.Trim())
            ?? throw new InvalidOperationException(
                $"The default paragraph style '{DefaultParagraphStyleId}' is not a paragraph style of the target document " +
                "or an OfficeIMO built-in paragraph style. Add the style to the template or change DefaultParagraphStyleId.");
    }

    /// <summary>Applies default page settings to the provided document instance.</summary>
    internal void ApplyDefaults(WordDocument document) {
        ArgumentNullException.ThrowIfNull(document);
        if (DefaultPageSize.HasValue) document.PageSetup.Size.PaperSize = DefaultPageSize.Value;
        if (DefaultOrientation.HasValue) document.PageSetup.Orientation = DefaultOrientation.Value;
    }
}
