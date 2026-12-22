namespace OfficeIMO.Markdown;

/// <summary>
/// Options controlling markdown serialization from the typed document model.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save: a native save
/// that would omit front matter or abbreviation definitions throws unless it is <see cref="OfficeLossPolicy.Report"/>.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the encoded output. Markdown output formats no culture-dependent values and reports no progress, so
/// <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class MarkdownSaveOptions : OfficeOutputOptions {
    /// <summary>Creates OfficeIMO-flavored markdown writer options.</summary>
    public MarkdownSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Output encoding, or null for UTF-8 without a byte-order mark.</summary>
    public Encoding? Encoding { get; set; }

    /// <summary>Creates default OfficeIMO-flavored markdown writer options.</summary>
    public static MarkdownSaveOptions CreateOfficeIMOProfile() => new MarkdownSaveOptions();

    /// <summary>Creates writer options for the requested output profile.</summary>
    public static MarkdownSaveOptions CreateProfile(MarkdownProfile profile) =>
        profile switch {
            MarkdownProfile.OfficeIMO => CreateOfficeIMOProfile(),
            MarkdownProfile.CommonMark => CreateCommonMarkProfile(),
            MarkdownProfile.GitHubFlavoredMarkdown => CreateGitHubFlavoredMarkdownProfile(),
            MarkdownProfile.Portable => CreatePortableProfile(),
            _ => throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unknown markdown output profile.")
        };

    /// <summary>
    /// Creates a CommonMark-oriented writer profile. GitHub-only constructs such as pipe tables are
    /// emitted using portable raw HTML fallbacks when a plain CommonMark representation does not exist.
    /// </summary>
    public static MarkdownSaveOptions CreateCommonMarkProfile() {
        var options = CreatePortableProfile();
        options.NewLine = "\n";
        options.FrontMatterRendering = MarkdownMetadataRenderingMode.Omit;
        options.AbbreviationDefinitionRendering = MarkdownMetadataRenderingMode.Omit;
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkTableMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkTaskListMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkDefinitionListMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkFootnoteDefinitionMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkDetailsMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkCustomContainerMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkParagraphLineStartMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddCommonMarkAttributedBlockMarkdownFallback(options);
        MarkdownInlineRenderBuiltInExtensions.AddCommonMarkGfmInlineMarkdownFallbacks(options);
        MarkdownInlineRenderBuiltInExtensions.AddCommonMarkAttributedInlineMarkdownFallback(options);
        return options;
    }

    /// <summary>
    /// Creates a GitHub Flavored Markdown-oriented writer profile for README and GitHub documentation output.
    /// </summary>
    public static MarkdownSaveOptions CreateGitHubFlavoredMarkdownProfile() {
        var options = new MarkdownSaveOptions {
            ImageRenderingMode = MarkdownImageRenderingMode.PortableMarkdown,
            AbbreviationDefinitionRendering = MarkdownMetadataRenderingMode.Omit,
            NewLine = "\n",
            UnorderedListMarker = '-'
        };
        MarkdownBlockRenderBuiltInExtensions.AddGitHubDefinitionListMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddGitHubCustomContainerMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddGitHubParagraphLineStartMarkdownFallback(options);
        MarkdownBlockRenderBuiltInExtensions.AddGitHubAttributedBlockMarkdownFallback(options);
        MarkdownInlineRenderBuiltInExtensions.AddGitHubOfficeInlineMarkdownFallbacks(options);
        MarkdownInlineRenderBuiltInExtensions.AddGitHubAttributedInlineMarkdownFallback(options);
        return options;
    }

    /// <summary>
    /// Creates a more portable markdown writer profile that degrades OfficeIMO-only blocks into broadly compatible markdown.
    /// </summary>
    public static MarkdownSaveOptions CreatePortableProfile() {
        var options = new MarkdownSaveOptions();
        options.ImageRenderingMode = MarkdownImageRenderingMode.PortableMarkdown;
        MarkdownBlockRenderBuiltInExtensions.AddPortableCalloutMarkdownFallback(options);
        return options;
    }

    /// <summary>
    /// Creates a markdown writer profile that emits raw HTML for image output.
    /// </summary>
    public static MarkdownSaveOptions CreateHtmlImageProfile() => new MarkdownSaveOptions {
        ImageRenderingMode = MarkdownImageRenderingMode.Html
    };

    /// <summary>
    /// Controls how image blocks and image inlines are serialized back to markdown text.
    /// </summary>
    public MarkdownImageRenderingMode ImageRenderingMode { get; set; } = MarkdownImageRenderingMode.RichMarkdown;

    /// <summary>
    /// Controls escaping of literal inline text and unstructured table strings. The default preserves existing
    /// output. <see cref="MarkdownTextEscapingMode.LiteralBackslash"/> prevents HTML and entity interpretation
    /// without introducing HTML character references or escaping ordinary parentheses.
    /// </summary>
    public MarkdownTextEscapingMode TextEscapingMode { get; set; } = MarkdownTextEscapingMode.Default;

    /// <summary>
    /// Controls how YAML front matter is emitted by <see cref="MarkdownDocument.ToMarkdown(MarkdownSaveOptions?, CancellationToken)"/>.
    /// </summary>
    public MarkdownMetadataRenderingMode FrontMatterRendering { get; set; } = MarkdownMetadataRenderingMode.Preserve;

    /// <summary>
    /// Controls how parse-owned abbreviation definitions are emitted by <see cref="MarkdownDocument.ToMarkdown(MarkdownSaveOptions?, CancellationToken)"/>.
    /// </summary>
    public MarkdownMetadataRenderingMode AbbreviationDefinitionRendering { get; set; } = MarkdownMetadataRenderingMode.Preserve;

    /// <summary>
    /// Optional line break to use in rendered Markdown. When unset, the platform default is used.
    /// </summary>
    public string? NewLine { get; set; }

    /// <summary>
    /// Marker used when rendering unordered list items. CommonMark-compatible values are <c>-</c>, <c>*</c>, and <c>+</c>.
    /// </summary>
    public char UnorderedListMarker { get; set; } = '-';

    /// <summary>
    /// Optional markdown block render extensions. Later registrations win when block types overlap.
    /// </summary>
    public IList<MarkdownBlockMarkdownRenderExtension> BlockRenderExtensions => _blockRenderExtensions ??= new List<MarkdownBlockMarkdownRenderExtension>();
    private List<MarkdownBlockMarkdownRenderExtension>? _blockRenderExtensions;
    internal IReadOnlyList<MarkdownBlockMarkdownRenderExtension>? BlockRenderExtensionsIfAny => _blockRenderExtensions is { Count: > 0 } ? _blockRenderExtensions : null;

    /// <summary>
    /// Optional markdown inline render extensions. Later registrations win when inline types overlap.
    /// </summary>
    public IList<MarkdownInlineMarkdownRenderExtension> InlineRenderExtensions => _inlineRenderExtensions ??= new List<MarkdownInlineMarkdownRenderExtension>();
    private List<MarkdownInlineMarkdownRenderExtension>? _inlineRenderExtensions;
    internal IReadOnlyList<MarkdownInlineMarkdownRenderExtension>? InlineRenderExtensionsIfAny => _inlineRenderExtensions is { Count: > 0 } ? _inlineRenderExtensions : null;

    /// <summary>
    /// Optional markdown block render extensions that match parsed blocks by final syntax kind.
    /// Later registrations win when syntax kinds overlap. These extensions run before type-based block extensions.
    /// </summary>
    public IList<MarkdownSyntaxBlockMarkdownRenderExtension> SyntaxBlockRenderExtensions => _syntaxBlockRenderExtensions ??= new List<MarkdownSyntaxBlockMarkdownRenderExtension>();
    private List<MarkdownSyntaxBlockMarkdownRenderExtension>? _syntaxBlockRenderExtensions;
    internal IReadOnlyList<MarkdownSyntaxBlockMarkdownRenderExtension>? SyntaxBlockRenderExtensionsIfAny => _syntaxBlockRenderExtensions is { Count: > 0 } ? _syntaxBlockRenderExtensions : null;

    /// <summary>
    /// Optional markdown inline render extensions that match parsed inlines by final syntax kind.
    /// Later registrations win when syntax kinds overlap. These extensions run before type-based inline extensions.
    /// </summary>
    public IList<MarkdownSyntaxInlineMarkdownRenderExtension> SyntaxInlineRenderExtensions => _syntaxInlineRenderExtensions ??= new List<MarkdownSyntaxInlineMarkdownRenderExtension>();
    private List<MarkdownSyntaxInlineMarkdownRenderExtension>? _syntaxInlineRenderExtensions;
    internal IReadOnlyList<MarkdownSyntaxInlineMarkdownRenderExtension>? SyntaxInlineRenderExtensionsIfAny => _syntaxInlineRenderExtensions is { Count: > 0 } ? _syntaxInlineRenderExtensions : null;

    /// <summary>
    /// Creates a shallow clone of the writer options while copying mutable collections.
    /// </summary>
    public MarkdownSaveOptions Clone() => (MarkdownSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = new MarkdownSaveOptions {
            Encoding = Encoding is { IsReadOnly: false } ? (Encoding)Encoding.Clone() : Encoding,
            ImageRenderingMode = ImageRenderingMode,
            TextEscapingMode = TextEscapingMode,
            FrontMatterRendering = FrontMatterRendering,
            AbbreviationDefinitionRendering = AbbreviationDefinitionRendering,
            NewLine = NewLine,
            UnorderedListMarker = UnorderedListMarker
        };
        if (_blockRenderExtensions != null) clone._blockRenderExtensions = new List<MarkdownBlockMarkdownRenderExtension>(_blockRenderExtensions);
        if (_inlineRenderExtensions != null) clone._inlineRenderExtensions = new List<MarkdownInlineMarkdownRenderExtension>(_inlineRenderExtensions);
        if (_syntaxBlockRenderExtensions != null) clone._syntaxBlockRenderExtensions = new List<MarkdownSyntaxBlockMarkdownRenderExtension>(_syntaxBlockRenderExtensions);
        if (_syntaxInlineRenderExtensions != null) clone._syntaxInlineRenderExtensions = new List<MarkdownSyntaxInlineMarkdownRenderExtension>(_syntaxInlineRenderExtensions);

        CopyOutputOptionsTo(clone);
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (NewLine != null && NewLine.Length == 0) throw new ArgumentException("NewLine cannot be empty.", nameof(NewLine));
        if (UnorderedListMarker != '-' && UnorderedListMarker != '*' && UnorderedListMarker != '+') {
            throw new ArgumentException("UnorderedListMarker must be '-', '*', or '+'.", nameof(UnorderedListMarker));
        }
        if (FrontMatterRendering is not (MarkdownMetadataRenderingMode.Preserve or MarkdownMetadataRenderingMode.Omit)) {
            throw new ArgumentOutOfRangeException(nameof(FrontMatterRendering), FrontMatterRendering, "Unknown front matter rendering mode.");
        }
        if (AbbreviationDefinitionRendering is not (MarkdownMetadataRenderingMode.Preserve or MarkdownMetadataRenderingMode.Omit)) {
            throw new ArgumentOutOfRangeException(nameof(AbbreviationDefinitionRendering), AbbreviationDefinitionRendering, "Unknown abbreviation definition rendering mode.");
        }
        RejectCulture("Markdown");
        if (Progress != null) throw new ArgumentException("Markdown output reports no progress, so Progress must stay null.", nameof(Progress));
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static MarkdownSaveOptions Snapshot(MarkdownSaveOptions? options) {
        MarkdownSaveOptions copy = options?.Clone() ?? new MarkdownSaveOptions();
        copy.Validate();
        return copy;
    }
}
