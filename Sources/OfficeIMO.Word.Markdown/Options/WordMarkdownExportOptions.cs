using OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown;

/// <summary>Options for converting a Word document to Markdown.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.Culture"/> formats the labels of charts drawn as images; null keeps them invariant. Other text,
/// field results included, is written as stored. The conversion reports no progress, so <see cref="OfficeOutputOptions.Progress"/>
/// must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class WordMarkdownExportOptions : OfficeOutputOptions {
    private MarkdownSaveOptions _output = new();

    /// <summary>
    /// Font family whose runs become inline code. When null, the installed font that
    /// <see cref="WordFontResolver.Resolve(string)"/> returns for "monospace" marks code.
    /// </summary>
    public string? CodeFontFamily { get; set; }

    /// <summary>Keeps underlined text in &lt;u&gt; tags.</summary>
    public bool IncludeUnderline { get; set; }

    /// <summary>Keeps highlighted text in == delimiters.</summary>
    public bool IncludeHighlight { get; set; }

    /// <summary>
    /// How images are written. <see cref="OfficeImageExportMode.Auto"/>, the default, writes files beside a Markdown file saved to a
    /// path and embeds data URIs everywhere else, including a save with <see cref="OfficeFileConflictPolicy.Rename"/>; <see cref="OfficeImageExportMode.Embedded"/> and
    /// <see cref="OfficeImageExportMode.Files"/> choose one for every call. Other values are rejected.
    /// </summary>
    public OfficeImageExportMode ImageExportMode { get; set; }

    /// <summary>
    /// Folder for image files. When null, a path save uses the folder of the Markdown file and other calls the current directory.
    /// A path save starts the name of each image, and of each SVG in a <see cref="VisualFallbackDirectory"/> you set, with the name of
    /// the Markdown file, so documents saved to one folder keep their own images.
    /// </summary>
    public string? ImageDirectory { get; set; }

    /// <summary>Maximum bytes of one image embedded as a data URI. Defaults to 32 MiB.</summary>
    public long MaxEmbeddedImageBytes { get; set; } = 32L * 1024L * 1024L;

    /// <summary>Maximum Word list nesting level read during conversion. The default is 128.</summary>
    public int MaxListNestingDepth { get; set; } = 128;

    /// <summary>
    /// Writes externally linked images as Markdown image references. When off, an image whose bytes are not stored in the
    /// document fails the conversion.
    /// </summary>
    public bool FallbackExternalImagesToLinks { get; set; } = true;

    /// <summary>How page breaks are written. Defaults to <see cref="WordMarkdownPageBreakMode.SemanticBlock"/>, which converts back to a page break.</summary>
    public WordMarkdownPageBreakMode PageBreakMode { get; set; } = WordMarkdownPageBreakMode.SemanticBlock;

    /// <summary>
    /// What to write for Word content without a Markdown form: a paragraph that names the content, or nothing, the default.
    /// The report lists the loss either way.
    /// </summary>
    public OfficeUnsupportedContentMode UnsupportedContent { get; set; } = OfficeUnsupportedContentMode.Omit;

    /// <summary>
    /// Whether visual content such as charts is drawn as an SVG image. Defaults to
    /// <see cref="WordMarkdownVisualFallbackMode.None"/>, which keeps the Markdown semantic.
    /// </summary>
    public WordMarkdownVisualFallbackMode VisualFallbackMode { get; set; } = WordMarkdownVisualFallbackMode.None;

    /// <summary>
    /// Folder for the SVG files of <see cref="WordMarkdownVisualFallbackMode.SvgFile"/>. When null, a path save uses an
    /// <c>.assets</c> folder next to the Markdown file.
    /// </summary>
    public string? VisualFallbackDirectory { get; set; }

    /// <summary>Path prefix for links to those SVG files. When null, a path save uses the path relative to the Markdown file.</summary>
    public string? VisualFallbackPathPrefix { get; set; }

    /// <summary>
    /// Writes section headers and footers as semantic fenced blocks instead of omitting them. The blocks hold Markdown and can be
    /// read back with <see cref="MarkdownWordExportOptions.CreateReaderOptions"/>.
    /// </summary>
    public bool IncludeHeadersAndFootersAsSemanticBlocks { get; set; }

    /// <summary>
    /// Markdown writer settings, including the encoding and line break, used when the conversion saves. The shared settings of
    /// this object (loss policy, file conflict, output byte limit) replace the ones on this nested object for the call.
    /// </summary>
    public MarkdownSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy.</summary>
    public WordMarkdownExportOptions Clone() => (WordMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new WordMarkdownExportOptions {
            CodeFontFamily = CodeFontFamily,
            IncludeUnderline = IncludeUnderline,
            IncludeHighlight = IncludeHighlight,
            ImageExportMode = ImageExportMode,
            ImageDirectory = ImageDirectory,
            MaxEmbeddedImageBytes = MaxEmbeddedImageBytes,
            MaxListNestingDepth = MaxListNestingDepth,
            FallbackExternalImagesToLinks = FallbackExternalImagesToLinks,
            PageBreakMode = PageBreakMode,
            UnsupportedContent = UnsupportedContent,
            VisualFallbackMode = VisualFallbackMode,
            VisualFallbackDirectory = VisualFallbackDirectory,
            VisualFallbackPathPrefix = VisualFallbackPathPrefix,
            IncludeHeadersAndFootersAsSemanticBlocks = IncludeHeadersAndFootersAsSemanticBlocks,
            Output = _output.Clone(),
            DiagnosticSink = DiagnosticSink,
            WarningSink = WarningSink,
            ImagePathPrefix = ImagePathPrefix,
            ImageFileNamePrefix = ImageFileNamePrefix,
            VisualFallbackFileNamePrefix = VisualFallbackFileNamePrefix
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Word to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
        if (ImageExportMode is not (OfficeImageExportMode.Auto or OfficeImageExportMode.Embedded or OfficeImageExportMode.Files))
            throw new ArgumentOutOfRangeException(nameof(ImageExportMode), ImageExportMode, "Word to Markdown writes images as Auto, Embedded or Files.");
        if (MaxEmbeddedImageBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxEmbeddedImageBytes), "The embedded image limit must be positive.");
        if (MaxListNestingDepth < 1) throw new ArgumentOutOfRangeException(nameof(MaxListNestingDepth), "The list nesting limit must be positive.");
        if (!Enum.IsDefined(typeof(WordMarkdownPageBreakMode), PageBreakMode)) throw new ArgumentOutOfRangeException(nameof(PageBreakMode));
        if (!Enum.IsDefined(typeof(OfficeUnsupportedContentMode), UnsupportedContent)) throw new ArgumentOutOfRangeException(nameof(UnsupportedContent));
        if (!Enum.IsDefined(typeof(WordMarkdownVisualFallbackMode), VisualFallbackMode)) throw new ArgumentOutOfRangeException(nameof(VisualFallbackMode));
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on; the nested writer options take this object's shared settings.</summary>
    internal static WordMarkdownExportOptions CreateEffective(WordMarkdownExportOptions? options) {
        WordMarkdownExportOptions effective = options?.Clone() ?? new WordMarkdownExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        // The culture formats chart labels; the Markdown writer has no values to format with it.
        effective._output.Culture = null;
        effective.Validate();
        return effective;
    }

    internal Action<WordMarkdownConversionDiagnostic>? DiagnosticSink { get; set; }
    internal Action<string>? WarningSink { get; set; }

    /// <summary>Path from the saved Markdown file to <see cref="ImageDirectory"/>, set by path saves.</summary>
    internal string? ImagePathPrefix { get; set; }

    /// <summary>Start of the name of each image file, set by path saves.</summary>
    internal string? ImageFileNamePrefix { get; set; }

    /// <summary>Start of the name of each visual fallback file, set by path saves to a folder the caller chose.</summary>
    internal string? VisualFallbackFileNamePrefix { get; set; }

    /// <summary>Records a finding in the conversion report unless the same message already has a typed one.</summary>
    internal void Warn(string message) => WarningSink?.Invoke(message);

    /// <summary>Creates reader options that understand the Word-specific semantic fenced blocks emitted by this converter.</summary>
    internal MarkdownLoadOptions CreateReaderOptions(
        MarkdownProfile profile = MarkdownProfile.OfficeIMO) {
        var options = MarkdownLoadOptions.CreateProfile(profile);
        WordMarkdownSemanticBlocks.ConfigureReaderOptions(options);
        return options;
    }
}
