namespace OfficeIMO.Markdown.Html;

using AngleSharp.Dom;
using OfficeIMO.Html;

/// <summary>
/// Options controlling HTML to Markdown conversion.
/// </summary>
/// <remarks>
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class HtmlMarkdownExportOptions : OfficeOutputOptions {
    private MarkdownSaveOptions _output = new MarkdownSaveOptions();
    private HashSet<string>? _appliedPluginIds;
    private HashSet<string>? _appliedFeaturePackIds;

    /// <summary>Creates the default OfficeIMO-flavored conversion profile.</summary>
    public static HtmlMarkdownExportOptions CreateOfficeIMOProfile() => new HtmlMarkdownExportOptions();

    /// <summary>Creates conversion options for the requested Markdown output profile.</summary>
    public static HtmlMarkdownExportOptions CreateProfile(MarkdownProfile profile) =>
        profile switch {
            MarkdownProfile.OfficeIMO => CreateOfficeIMOProfile(),
            MarkdownProfile.CommonMark => CreateCommonMarkProfile(),
            MarkdownProfile.GitHubFlavoredMarkdown => CreateGitHubFlavoredMarkdownProfile(),
            MarkdownProfile.Portable => CreatePortableProfile(),
            _ => throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unknown HTML-to-Markdown output profile.")
        };

    /// <summary>
    /// Creates a CommonMark-oriented conversion profile. The intermediate OfficeIMO document model is preserved,
    /// while markdown serialization avoids GitHub-only output where practical.
    /// </summary>
    public static HtmlMarkdownExportOptions CreateCommonMarkProfile() => new HtmlMarkdownExportOptions {
        EscapeMarkdownLineStarts = true,
        Output = MarkdownSaveOptions.CreateCommonMarkProfile()
    };

    /// <summary>
    /// Creates a GitHub Flavored Markdown-oriented conversion profile for README and GitHub documentation output.
    /// </summary>
    public static HtmlMarkdownExportOptions CreateGitHubFlavoredMarkdownProfile() => new HtmlMarkdownExportOptions {
        SmartHref = true,
        Output = MarkdownSaveOptions.CreateGitHubFlavoredMarkdownProfile()
    };

    /// <summary>
    /// Creates a portable conversion profile that serializes the converted document with portable markdown fallbacks.
    /// </summary>
    public static HtmlMarkdownExportOptions CreatePortableProfile() => new HtmlMarkdownExportOptions {
        Output = MarkdownSaveOptions.CreatePortableProfile()
    };

    /// <summary>
    /// Optional base URI used to resolve relative links and image sources.
    /// </summary>
    public Uri? BaseUri { get; set; }

    /// <summary>
    /// When true, only the body contents are converted when a body element is present.
    /// </summary>
    public bool BodyContentsOnly { get; set; } = true;

    /// <summary>
    /// When true, script/style/noscript/template elements are ignored.
    /// </summary>
    public bool RemoveScriptsAndStyles { get; set; } = true;

    /// <summary>
    /// When true, links whose label already represents the target are emitted as plain text.
    /// </summary>
    public bool SmartHref { get; set; }

    /// <summary>
    /// Controls how unsupported block-level elements are converted.
    /// </summary>
    public MarkdownHtmlUnknownTagHandling UnknownBlockHandling { get; set; } = MarkdownHtmlUnknownTagHandling.Preserve;

    /// <summary>
    /// Controls how unsupported inline elements are converted.
    /// </summary>
    public MarkdownHtmlUnknownTagHandling UnknownInlineHandling { get; set; } = MarkdownHtmlUnknownTagHandling.Preserve;

    /// <summary>
    /// When true, plain text imported from HTML is escaped when it could be interpreted as a Markdown block marker.
    /// </summary>
    public bool EscapeMarkdownLineStarts { get; set; }

    /// <summary>
    /// Shared URL policy applied before hyperlink URLs are materialized into the Markdown model.
    /// </summary>
    public HtmlUrlPolicy UrlPolicy { get; set; } = HtmlUrlPolicy.CreateOfficeIMOProfile();

    /// <summary>
    /// Optional separate policy for image and media sources. When omitted, <see cref="UrlPolicy"/>
    /// is used so existing callers retain their single-policy behavior.
    /// </summary>
    public HtmlUrlPolicy? ResourceUrlPolicy { get; set; }

    /// <summary>
    /// What to do with base64 <c>data:</c> images in the HTML. <see cref="OfficeImageExportMode.Embedded"/>, the default, and
    /// <see cref="OfficeImageExportMode.Auto"/> keep them in the Markdown, <see cref="OfficeImageExportMode.Files"/> writes them to
    /// <see cref="ImageDirectory"/>, and <see cref="OfficeImageExportMode.None"/> drops them.
    /// <see cref="OfficeImageExportMode.Placeholder"/> is rejected. Images with a normal address always keep it.
    /// </summary>
    public OfficeImageExportMode ImageExportMode { get; set; } = OfficeImageExportMode.Embedded;

    /// <summary>
    /// Directory that receives image files. Required when <see cref="ImageExportMode"/> is <see cref="OfficeImageExportMode.Files"/>.
    /// </summary>
    public string? ImageDirectory { get; set; }

    /// <summary>
    /// Optional file name factory for image files. Arguments are the zero-based image index and MIME type.
    /// </summary>
    public Func<int, string, string>? ImageFileNameGenerator { get; set; }

    /// <summary>
    /// Controls whether low-value metadata inside repeated listing cards should be preserved or suppressed.
    /// </summary>
    public MarkdownHtmlListingCardMetadataMode ListingCardMetadataMode { get; set; } = MarkdownHtmlListingCardMetadataMode.Preserve;

    /// <summary>
    /// How the Markdown text is written: flavor, encoding, line endings. The loss policy, file conflict and output limit of these
    /// conversion options apply to it.
    /// </summary>
    public MarkdownSaveOptions Output {
        get => _output;
        set => _output = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Optional maximum input length, in characters, accepted by HTML-to-markdown conversion.
    /// When set and exceeded, conversion fails fast with an <see cref="ArgumentOutOfRangeException"/>.
    /// </summary>
    public int? MaxInputCharacters { get; set; }

    /// <summary>
    /// Maximum logical columns produced by expanding HTML table colspan attributes.
    /// Values must be between 1 and 4096.
    /// </summary>
    public int MaxTableExpandedColumns { get; set; } = TableBlock.MaxEffectiveColumnCount;

    /// <summary>
    /// Maximum number of term/definition entry pairs materialized while converting HTML definition lists.
    /// Values must be between 1 and 1,000,000.
    /// </summary>
    public int MaxDefinitionListEntryExpansions { get; set; } = 10_000;

    /// <summary>
    /// Optional ordered post-conversion document transforms applied to the intermediate <see cref="MarkdownDocument"/>.
    /// </summary>
    /// <example>
    /// <code>
    /// var options = HtmlMarkdownExportOptions.CreatePortableProfile();
    /// options.DocumentTransforms.Add(
    ///     new MarkdownJsonVisualCodeBlockTransform(MarkdownVisualFenceLanguageMode.GenericSemanticFence));
    ///
    /// var document = HtmlConversionDocument.Parse(html).ToMarkdown(options);
    /// </code>
    /// </example>
    public IList<IMarkdownDocumentTransform> DocumentTransforms => _documentTransforms ??= new List<IMarkdownDocumentTransform>();
    private List<IMarkdownDocumentTransform>? _documentTransforms;

    /// <summary>
    /// Optional ordered custom HTML element block converters used before the base converter falls
    /// back to generic block handling.
    /// </summary>
    public IList<MarkdownHtmlBlockConverter> ElementBlockConverters => _elementBlockConverters ??= new List<MarkdownHtmlBlockConverter>();
    private List<MarkdownHtmlBlockConverter>? _elementBlockConverters;

    /// <summary>
    /// Optional ordered custom HTML inline element converters used before the base converter falls
    /// back to generic inline handling.
    /// </summary>
    public IList<MarkdownHtmlInlineConverter> InlineElementConverters => _inlineElementConverters ??= new List<MarkdownHtmlInlineConverter>();
    private List<MarkdownHtmlInlineConverter>? _inlineElementConverters;

    /// <summary>
    /// Optional ordered visual-host round-trip hints used when shared <c>data-omd-*</c> elements
    /// should recover richer semantic fenced blocks than the default visual-contract mapping.
    /// </summary>
    public IList<MarkdownVisualElementRoundTripHint> VisualElementRoundTripHints => _visualElementRoundTripHints ??= new List<MarkdownVisualElementRoundTripHint>();
    private List<MarkdownVisualElementRoundTripHint>? _visualElementRoundTripHints;

    /// <summary>
    /// CSS selectors for elements that should be removed before conversion.
    /// </summary>
    public ISet<string> ExcludeSelectors => _excludeSelectors ??= new HashSet<string>(StringComparer.Ordinal);
    private HashSet<string>? _excludeSelectors;

    /// <summary>
    /// Predicates for elements that should be removed before conversion. Return <see langword="true"/> to remove an element.
    /// </summary>
    public IList<Func<OfficeIMO.Html.Dom.HtmlElement, bool>> ElementFilters => _elementFilters ??= new List<Func<OfficeIMO.Html.Dom.HtmlElement, bool>>();
    private List<Func<OfficeIMO.Html.Dom.HtmlElement, bool>>? _elementFilters;

    /// <summary>
    /// Maps an HTML tag name to another tag name before built-in conversion is selected.
    /// </summary>
    public IDictionary<string, string> TagAliases => _tagAliases ??= new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    private Dictionary<string, string>? _tagAliases;

    /// <summary>
    /// Tag names that should be emitted as raw HTML without converting their children.
    /// </summary>
    public ISet<string> PassThroughTags => _passThroughTags ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private HashSet<string>? _passThroughTags;

    /// <summary>
    /// Marks a renderer plugin's HTML-ingestion contract as applied to these options.
    /// </summary>
    // Read by the converter for every element, without creating the collections.
    internal bool HasTagAliases => _tagAliases is { Count: > 0 };
    internal bool HasPassThroughTags => _passThroughTags is { Count: > 0 };
    internal bool HasElementBlockConverters => _elementBlockConverters is { Count: > 0 };
    internal bool HasInlineElementConverters => _inlineElementConverters is { Count: > 0 };
    internal bool HasElementRemovals => _excludeSelectors is { Count: > 0 } || _elementFilters is { Count: > 0 };
    internal IReadOnlyList<IMarkdownDocumentTransform>? DocumentTransformsIfAny => _documentTransforms;

    internal bool TryMarkPluginApplied(string pluginId) {
        ArgumentException.ThrowIfNullOrWhiteSpace(pluginId);

        return (_appliedPluginIds ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase)).Add(pluginId.Trim());
    }

    /// <summary>
    /// Returns <see langword="true"/> when the supplied renderer plugin id has already been
    /// applied as an HTML-ingestion contract to these options.
    /// </summary>
    internal bool HasPluginId(string pluginId) {
        ArgumentException.ThrowIfNullOrWhiteSpace(pluginId);

        return _appliedPluginIds?.Contains(pluginId.Trim()) == true;
    }

    /// <summary>
    /// Marks a renderer feature pack's HTML-ingestion contract as applied to these options.
    /// </summary>
    internal bool TryMarkFeaturePackApplied(string featurePackId) {
        ArgumentException.ThrowIfNullOrWhiteSpace(featurePackId);

        return (_appliedFeaturePackIds ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase)).Add(featurePackId.Trim());
    }

    /// <summary>
    /// Returns <see langword="true"/> when the supplied renderer feature-pack id has already been
    /// applied as an HTML-ingestion contract to these options.
    /// </summary>
    internal bool HasFeaturePackId(string featurePackId) {
        ArgumentException.ThrowIfNullOrWhiteSpace(featurePackId);

        return _appliedFeaturePackIds?.Contains(featurePackId.Trim()) == true;
    }

    /// <summary>
    /// Creates a copy of the current options instance so callers can reuse option templates safely.
    /// </summary>
    /// <returns>A new <see cref="HtmlMarkdownExportOptions"/> with the same option values.</returns>
    public HtmlMarkdownExportOptions Clone() => (HtmlMarkdownExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var clone = new HtmlMarkdownExportOptions {
            BaseUri = BaseUri,
            BodyContentsOnly = BodyContentsOnly,
            RemoveScriptsAndStyles = RemoveScriptsAndStyles,
            SmartHref = SmartHref,
            UnknownBlockHandling = UnknownBlockHandling,
            UnknownInlineHandling = UnknownInlineHandling,
            EscapeMarkdownLineStarts = EscapeMarkdownLineStarts,
            UrlPolicy = UrlPolicy?.Clone() ?? HtmlUrlPolicy.CreateOfficeIMOProfile(),
            ResourceUrlPolicy = ResourceUrlPolicy?.Clone(),
            ImageExportMode = ImageExportMode,
            ImageDirectory = ImageDirectory,
            ImageFileNameGenerator = ImageFileNameGenerator,
            ListingCardMetadataMode = ListingCardMetadataMode,
            Output = _output.Clone(),
            ImageFiles = ImageFiles,
            MaxInputCharacters = MaxInputCharacters,
            MaxTableExpandedColumns = MaxTableExpandedColumns,
            MaxDefinitionListEntryExpansions = MaxDefinitionListEntryExpansions
        };

        for (var i = 0; i < _documentTransforms?.Count; i++) {
            var transform = _documentTransforms[i];
            if (transform != null) {
                clone.DocumentTransforms.Add(transform);
            }
        }

        for (var i = 0; i < _elementBlockConverters?.Count; i++) {
            var converter = _elementBlockConverters[i];
            if (converter != null) {
                clone.ElementBlockConverters.Add(converter);
            }
        }

        for (var i = 0; i < _inlineElementConverters?.Count; i++) {
            var converter = _inlineElementConverters[i];
            if (converter != null) {
                clone.InlineElementConverters.Add(converter);
            }
        }

        for (var i = 0; i < _visualElementRoundTripHints?.Count; i++) {
            var hint = _visualElementRoundTripHints[i];
            if (hint != null) {
                clone.VisualElementRoundTripHints.Add(hint);
            }
        }

        foreach (var selector in _excludeSelectors ?? []) {
            if (!string.IsNullOrWhiteSpace(selector)) {
                clone.ExcludeSelectors.Add(selector);
            }
        }

        for (var i = 0; i < _elementFilters?.Count; i++) {
            var filter = _elementFilters[i];
            if (filter != null) {
                clone.ElementFilters.Add(filter);
            }
        }

        foreach (var alias in _tagAliases ?? []) {
            if (!string.IsNullOrWhiteSpace(alias.Key) && !string.IsNullOrWhiteSpace(alias.Value)) {
                clone.TagAliases[alias.Key] = alias.Value;
            }
        }

        foreach (var tagName in _passThroughTags ?? []) {
            if (!string.IsNullOrWhiteSpace(tagName)) {
                clone.PassThroughTags.Add(tagName);
            }
        }

        if (_appliedPluginIds != null) clone._appliedPluginIds = new HashSet<string>(_appliedPluginIds, StringComparer.OrdinalIgnoreCase);

        if (_appliedFeaturePackIds != null) clone._appliedFeaturePackIds = new HashSet<string>(_appliedFeaturePackIds, StringComparer.OrdinalIgnoreCase);

        CopyOutputOptionsTo(clone);
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Markdown");
        if (Progress != null) throw new ArgumentException("HTML to Markdown reports no progress, so Progress must stay null.", nameof(Progress));
        if (ImageExportMode is not (OfficeImageExportMode.Auto or OfficeImageExportMode.Embedded or OfficeImageExportMode.Files or OfficeImageExportMode.None)) {
            throw new ArgumentOutOfRangeException(nameof(ImageExportMode), "HTML to Markdown embeds images, writes files or drops them.");
        }
        if (ImageExportMode == OfficeImageExportMode.Files && string.IsNullOrWhiteSpace(ImageDirectory)) {
            throw new ArgumentException("ImageDirectory is required when ImageExportMode is Files.", nameof(ImageDirectory));
        }
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(UnknownBlockHandling)) throw new ArgumentOutOfRangeException(nameof(UnknownBlockHandling));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(UnknownInlineHandling)) throw new ArgumentOutOfRangeException(nameof(UnknownInlineHandling));
        if (!OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(ListingCardMetadataMode)) throw new ArgumentOutOfRangeException(nameof(ListingCardMetadataMode));
        if (MaxTableExpandedColumns < 1 || MaxTableExpandedColumns > TableBlock.MaxEffectiveColumnCount) {
            throw new ArgumentOutOfRangeException(nameof(MaxTableExpandedColumns), MaxTableExpandedColumns, "MaxTableExpandedColumns must be between 1 and 4096.");
        }
        if (MaxDefinitionListEntryExpansions < 1 || MaxDefinitionListEntryExpansions > 1_000_000) {
            throw new ArgumentOutOfRangeException(nameof(MaxDefinitionListEntryExpansions), MaxDefinitionListEntryExpansions, "MaxDefinitionListEntryExpansions must be between 1 and 1,000,000.");
        }
        _output.Validate();
    }

    /// <summary>The validated copy an entry point works on, with the shared output settings applied to <see cref="Output"/>.</summary>
    internal static HtmlMarkdownExportOptions CreateEffective(HtmlMarkdownExportOptions? options) {
        HtmlMarkdownExportOptions effective = options?.Clone() ?? new HtmlMarkdownExportOptions();
        effective.CopyOutputOptionsTo(effective._output);
        effective.Validate();
        return effective;
    }

    /// <summary>Image files of the running conversion. Only the conversion's own copy of the options has one.</summary>
    internal HtmlMarkdownImageFiles? ImageFiles { get; set; }

    internal bool EmbedsImages => ImageExportMode is OfficeImageExportMode.Auto or OfficeImageExportMode.Embedded;
    internal bool PreservesUnknownBlocks => UnknownBlockHandling == MarkdownHtmlUnknownTagHandling.Preserve;
    internal bool PreservesUnknownInlines => UnknownInlineHandling == MarkdownHtmlUnknownTagHandling.Preserve;
}
