using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Html;
using OfficeIMO.Markdown;

namespace OfficeIMO.Markdown.Html;

/// <summary>
/// Converts HTML fragments or documents into OfficeIMO.Markdown documents.
/// </summary>
internal sealed partial class HtmlToMarkdownConverter {
    private readonly List<HtmlDiagnostic> _diagnostics = new();
    private readonly System.Threading.CancellationToken _cancellationToken;
    private readonly HtmlUrlPolicy? _newlyParsedResourcePolicy;
    private readonly HtmlConversionLimits _limits;

    internal HtmlToMarkdownConverter(System.Threading.CancellationToken cancellationToken = default,
        HtmlUrlPolicy? newlyParsedResourcePolicy = null, HtmlConversionLimits? limits = null) {
        _limits = limits ?? HtmlConversionLimits.Default;
        _cancellationToken = cancellationToken;
        _newlyParsedResourcePolicy = newlyParsedResourcePolicy;
    }

    internal IReadOnlyList<HtmlDiagnostic> Diagnostics => _diagnostics;

    internal sealed class ConversionContext {
        public ConversionContext(HtmlMarkdownExportOptions options, System.Threading.CancellationToken cancellationToken = default,
            HtmlUrlPolicy? newlyParsedResourcePolicy = null, HtmlConversionLimits? limits = null) {
            Limits = limits ?? HtmlConversionLimits.Default;
            Options = options ?? throw new ArgumentNullException(nameof(options));
            CancellationToken = cancellationToken;
            NewlyParsedResourcePolicy = newlyParsedResourcePolicy;
        }

        public HtmlMarkdownExportOptions Options { get; }
        public System.Threading.CancellationToken CancellationToken { get; }
        public HtmlUrlPolicy? NewlyParsedResourcePolicy { get; }
        /// <summary>Limits for markup that is parsed during the conversion, such as noscript fallbacks.</summary>
        public HtmlConversionLimits Limits { get; }
        public bool ProcessingNewlyParsedMedia { get; set; }
        public HtmlUrlPolicy EffectiveResourcePolicy => ProcessingNewlyParsedMedia && NewlyParsedResourcePolicy != null
            ? NewlyParsedResourcePolicy : Options.ResourceUrlPolicy ?? Options.UrlPolicy;
        // The collections below serve documents with images, nested markup or findings, so they are created on demand.
        public List<HtmlDiagnostic> Diagnostics => _diagnosticsList ??= new List<HtmlDiagnostic>();
        internal bool HasDiagnostics => _diagnosticsList != null;
        private List<HtmlDiagnostic>? _diagnosticsList;
        public int SavedBase64ImageCount { get; set; }
        /// <summary>The elements whose broken picture data is reported; an element can be read more than once.</summary>
        internal HashSet<IElement> ReportedBrokenImages => _reportedBrokenImages ??= new HashSet<IElement>();
        private HashSet<IElement>? _reportedBrokenImages;
        public int DefinitionListEntryExpansionCount { get; set; }
        public Dictionary<string, string> SavedBase64ImagesBySource => _savedBase64ImagesBySource ??= new Dictionary<string, string>(StringComparer.Ordinal);
        private Dictionary<string, string>? _savedBase64ImagesBySource;
        internal Dictionary<IElement, bool> BlockDescendantCache => _blockDescendantCache ??= new Dictionary<IElement, bool>();
        private Dictionary<IElement, bool>? _blockDescendantCache;
        internal Stack<(IElement Element, bool Expanded)> PendingBlockDescendants => _pendingBlockDescendants ??= new Stack<(IElement Element, bool Expanded)>();
        private Stack<(IElement Element, bool Expanded)>? _pendingBlockDescendants;
        // The first fallback media among the noscript children of a parent, or null when there is none.
        internal Dictionary<IElement, IElement?> NoscriptMediaByParent => _noscriptMediaByParent ??= new Dictionary<IElement, IElement?>();
        private Dictionary<IElement, IElement?>? _noscriptMediaByParent;
        internal Dictionary<IElement, ImageBlock?> NoscriptPictureImages => _noscriptPictureImages ??= new Dictionary<IElement, ImageBlock?>();
        private Dictionary<IElement, ImageBlock?>? _noscriptPictureImages;
        internal HtmlFootnoteConversionState Footnotes { get; set; } = HtmlFootnoteConversionState.Empty;
    }

    /// <summary>
    /// Converts a prepared HTML DOM into Markdown text without reparsing source text.
    /// </summary>
    public string Convert(IHtmlDocument document, HtmlMarkdownExportOptions? options = null) {
        var effectiveOptions = HtmlMarkdownExportOptions.CreateEffective(options);
        return ConvertToDocument(document, effectiveOptions).ToMarkdown(effectiveOptions.Output, _cancellationToken);
    }

    /// <summary>
    /// Converts a prepared HTML DOM into a Markdown document without mutating the caller's DOM.
    /// </summary>
    public MarkdownDocument ConvertToDocument(IHtmlDocument document, HtmlMarkdownExportOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        var effectiveOptions = HtmlMarkdownExportOptions.CreateEffective(options);
        IHtmlDocument filteredDocument = PrepareDocument(document, effectiveOptions, _cancellationToken);
        return ConvertFilteredDocument(filteredDocument, effectiveOptions, ReadDocumentFacts(filteredDocument));
    }

    /// <summary>
    /// Converts an independently owned DOM after applying operation filters in place. The caller
    /// supplies the original input length so bounded conversion does not have to serialize the DOM.
    /// </summary>
    internal MarkdownDocument ConvertPreparedDocumentToDocument(
        IHtmlDocument document,
        HtmlMarkdownExportOptions effectiveOptions,
        int sourceLength) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(effectiveOptions);
        _cancellationToken.ThrowIfCancellationRequested();
        ValidateInputLength(sourceLength, effectiveOptions.MaxInputCharacters);
        ApplyHtmlFilters(document.DocumentElement, effectiveOptions, _cancellationToken);
        return ConvertFilteredDocument(document, effectiveOptions, ReadDocumentFacts(document));
    }

    /// <summary>
    /// Converts a caller-owned read-only DOM when no operation requires source mutation.
    /// </summary>
    internal MarkdownDocument ConvertReadOnlyDocumentToDocument(
        IHtmlDocument document,
        HtmlMarkdownExportOptions effectiveOptions,
        int sourceLength) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(effectiveOptions);
        _cancellationToken.ThrowIfCancellationRequested();
        ValidateInputLength(sourceLength, effectiveOptions.MaxInputCharacters);
        // Native table materialization changes the DOM. Clone only when this
        // read-only projection actually contains an ARIA table candidate.
        DocumentFacts facts = ReadDocumentFacts(document);
        IHtmlDocument conversionDocument = facts.HasRoleTable
            ? HtmlDocumentParser.CloneDocument(document, _cancellationToken)
            : document;
        return ConvertFilteredDocument(conversionDocument, effectiveOptions, facts);
    }

    /// <summary>
    /// Creates the filtered, caller-independent DOM used by the converter and internal
    /// projection consumers without introducing a second HTML parsing path. A document that the
    /// caller <paramref name="owns"/> is filtered in place instead of in a copy.
    /// </summary>
    internal static IHtmlDocument PrepareDocument(IHtmlDocument document, HtmlMarkdownExportOptions effectiveOptions, System.Threading.CancellationToken cancellationToken = default, bool owns = false) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(effectiveOptions);
        cancellationToken.ThrowIfCancellationRequested();
        IHtmlDocument filteredDocument = owns ? document : HtmlDocumentParser.CloneDocument(document, cancellationToken);
        // Writing the whole document costs more than converting it, so only a limit asks for its length.
        if (effectiveOptions.MaxInputCharacters.HasValue)
            ValidateInputLength((filteredDocument.DocumentElement?.OuterHtml ?? string.Empty).Length, effectiveOptions.MaxInputCharacters);
        ApplyHtmlFilters(filteredDocument.DocumentElement, effectiveOptions, cancellationToken);
        return filteredDocument;
    }

    private MarkdownDocument ConvertFilteredDocument(IHtmlDocument document, HtmlMarkdownExportOptions effectiveOptions, DocumentFacts facts) {
        _cancellationToken.ThrowIfCancellationRequested();
        _diagnostics.Clear();
        if (facts.HasRoleTable) {
            HtmlRoleTableNormalizer.Normalize(
                document,
                onUnsupported: table => _diagnostics.Add(new HtmlDiagnostic(
                    "OfficeIMO.Markdown.Html",
                    HtmlConversionDiagnosticCodes.ContentApproximated,
                    "An ARIA table with unsupported row or cell structure remained in document flow instead of becoming a Markdown table.",
                    OfficeDiagnosticSeverity.Warning,
                    source: !string.IsNullOrEmpty(table.Id) ? "#" + table.Id : table.LocalName + "[role=table]",
                    detail: "unsupported ARIA table structure",
                    lossKind: OfficeConversionLossKind.Approximation)),
                retainOriginalCellElement: false);
        }
        if (facts.HasBaseElement) {
            effectiveOptions.BaseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(document, effectiveOptions.BaseUri);
        }

        var context = new ConversionContext(effectiveOptions, _cancellationToken, _newlyParsedResourcePolicy, _limits);

        INode root = HtmlDocumentParser.GetConversionRoot(document, effectiveOptions.BodyContentsOnly);
        if (facts.HasFootnoteDefinitionCandidate) {
            context.Footnotes = HtmlFootnoteConversionState.Create(root, _cancellationToken);
        }

        var markdown = MarkdownDocument.Create();
        markdown.AppendBlocks(ConvertNodesToBlocks(root.ChildNodes, context));
        if (context.HasDiagnostics) _diagnostics.AddRange(context.Diagnostics);

        if (effectiveOptions.DocumentTransformsIfAny == null) {
            _cancellationToken.ThrowIfCancellationRequested();
            return markdown;
        }

        MarkdownDocument result = MarkdownDocumentTransformPipeline.Apply(
            markdown,
            effectiveOptions.DocumentTransformsIfAny,
            new MarkdownDocumentTransformContext(MarkdownDocumentTransformSource.HtmlToMarkdown, sourceOptions: effectiveOptions), _cancellationToken);
        _cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    private struct DocumentFacts {
        internal bool HasRoleTable;
        internal bool HasBaseElement;
        internal bool HasFootnoteDefinitionCandidate;
    }

    // One walk finds out which special steps the document needs. Each of them depends on an attribute, so
    // elements without attributes are passed over.
    private DocumentFacts ReadDocumentFacts(IHtmlDocument document) {
        var facts = new DocumentFacts();
        var elements = new HtmlElementWalk(document);
        while (elements.Next() is { } element) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (element.Attributes.Length == 0) {
                continue;
            }

            facts.HasRoleTable |= element.LocalName != "table" && HtmlAccessibilitySemantics.HasRole(element, "table");
            facts.HasBaseElement |= element.LocalName.Equals("base", StringComparison.OrdinalIgnoreCase);
            facts.HasFootnoteDefinitionCandidate |= HtmlFootnoteConversionState.IsDefinitionCandidate(element);
        }

        return facts;
    }

    private static bool ShouldIgnoreElement(IElement element, ConversionContext context) {
        string name = element.TagName;
        if (context.Options.BodyContentsOnly
            && string.Equals(element.NamespaceUri, OfficeIMO.Html.Dom.HtmlElement.HtmlNamespace, StringComparison.Ordinal)
            && (name is "HEAD" or "META" or "LINK" or "BASE" or "TITLE")) {
            // Visible-content projections may carry document metadata into the
            // body. It is not article content even when raw HTML is preserved.
            return true;
        }
        if (!context.Options.RemoveScriptsAndStyles) {
            return ShouldSuppressListingCardMetadataElement(element, context);
        }

        return name.Equals("SCRIPT", StringComparison.OrdinalIgnoreCase)
               || name.Equals("STYLE", StringComparison.OrdinalIgnoreCase)
               || name.Equals("NOSCRIPT", StringComparison.OrdinalIgnoreCase)
               || name.Equals("TEMPLATE", StringComparison.OrdinalIgnoreCase)
               || ShouldSuppressListingCardMetadataElement(element, context);
    }

    private static bool ShouldSuppressListingCardMetadataElement(IElement element, ConversionContext context) {
        if (element == null
            || context?.Options == null
            || context.Options.ListingCardMetadataMode != MarkdownHtmlListingCardMetadataMode.SuppressInRepeatedCards) {
            return false;
        }

        return LooksLikeListingCardMetadataElement(element)
               && TryFindRepeatedListingCardRoot(element, out _);
    }

    private static bool LooksLikeListingCardMetadataElement(IElement element) {
        if (element == null) {
            return false;
        }

        string signalText = string.Join(" ",
            element.TagName,
            element.Id ?? string.Empty,
            element.ClassName ?? string.Empty,
            element.GetLowerCaseNamedAttribute("role") ?? string.Empty,
            element.GetLowerCaseNamedAttribute("data-testid") ?? string.Empty,
            element.GetLowerCaseNamedAttribute("itemprop") ?? string.Empty).ToLowerInvariant();

        if (signalText.Contains("post-date", StringComparison.Ordinal)
            || signalText.Contains("post-time", StringComparison.Ordinal)
            || signalText.Contains("entry-meta", StringComparison.Ordinal)
            || signalText.Contains("post-meta", StringComparison.Ordinal)
            || signalText.Contains("meta-author", StringComparison.Ordinal)
            || signalText.Contains("post-author", StringComparison.Ordinal)
            || signalText.Contains("post-meta-author", StringComparison.Ordinal)
            || signalText.Contains("post-meta-categories", StringComparison.Ordinal)
            || signalText.Contains("post-categories", StringComparison.Ordinal)
            || signalText.Contains("post-read-more", StringComparison.Ordinal)
            || signalText.Contains("read-more", StringComparison.Ordinal)
            || signalText.Contains("more-link", StringComparison.Ordinal)
            || signalText.Contains("post-links", StringComparison.Ordinal)
            || signalText.Contains("post-misc", StringComparison.Ordinal)
            || signalText.Contains("comment-link", StringComparison.Ordinal)
            || signalText.Contains("post-comments", StringComparison.Ordinal)) {
            return true;
        }

        if (element.TagName.Equals("A", StringComparison.OrdinalIgnoreCase)) {
            string inlineText = NormalizeBlockText(element.TextContent);
            if (inlineText.Equals("Read More", StringComparison.OrdinalIgnoreCase)
                || inlineText.Equals("Continue Reading", StringComparison.OrdinalIgnoreCase)
                || inlineText.Equals("Continue reading", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }

        return false;
    }

    private static bool TryFindRepeatedListingCardRoot(IElement element, out IElement? cardRoot) {
        cardRoot = null;
        for (IElement? current = element.ParentElement; current != null; current = current.ParentElement) {
            if (!LooksLikeListingCardRoot(current)) {
                continue;
            }

            if (HasRepeatedListingCardSiblings(current)) {
                cardRoot = current;
                return true;
            }
        }

        return false;
    }

    private static bool LooksLikeListingCardRoot(IElement element) {
        if (element == null) {
            return false;
        }

        string tag = element.TagName;
        if (!tag.Equals("ARTICLE", StringComparison.OrdinalIgnoreCase)
            && !tag.Equals("DIV", StringComparison.OrdinalIgnoreCase)
            && !tag.Equals("SECTION", StringComparison.OrdinalIgnoreCase)
            && !tag.Equals("LI", StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        bool hasTitleLink = element.QuerySelector("h1 a[href], h2 a[href], h3 a[href], h4 a[href], .entry-title a[href], .post-title a[href], a[rel='bookmark']") != null;
        bool hasMediaOrSummary = element.QuerySelector("img, picture, .summary, .excerpt, p") != null;
        if (!hasTitleLink || !hasMediaOrSummary) {
            return false;
        }

        if (tag.Equals("ARTICLE", StringComparison.OrdinalIgnoreCase)) {
            return true;
        }

        string signalText = string.Join(" ",
            element.Id ?? string.Empty,
            element.ClassName ?? string.Empty).ToLowerInvariant();

        return signalText.Contains("post", StringComparison.Ordinal)
               || signalText.Contains("entry", StringComparison.Ordinal)
               || signalText.Contains("card", StringComparison.Ordinal)
               || signalText.Contains("teaser", StringComparison.Ordinal)
               || signalText.Contains("listing", StringComparison.Ordinal)
               || signalText.Contains("timeline", StringComparison.Ordinal)
               || signalText.Contains("blog", StringComparison.Ordinal)
               || signalText.Contains("feed", StringComparison.Ordinal)
               || signalText.Contains("item", StringComparison.Ordinal);
    }

    private static bool HasRepeatedListingCardSiblings(IElement candidate) {
        IElement? parent = candidate.ParentElement;
        if (parent == null) {
            return false;
        }

        int siblingCardCount = 0;
        foreach (IElement sibling in parent.Children) {
            if (!LooksLikeListingCardRoot(sibling)) {
                continue;
            }

            siblingCardCount++;
            if (siblingCardCount >= 2) {
                return true;
            }
        }

        return false;
    }

    private static string ResolveUrl(string? rawUrl, ConversionContext context) {
        if (string.IsNullOrWhiteSpace(rawUrl)) {
            return string.Empty;
        }

        string candidate = rawUrl!.Trim();
        return HtmlUrlPolicyEvaluator.ResolveUrl(candidate, context.Options.BaseUri, context.Options.UrlPolicy);
    }

    private static string ResolveResourceUrl(string? rawUrl, ConversionContext context) {
        if (string.IsNullOrWhiteSpace(rawUrl)) return string.Empty;
        string candidate = rawUrl!.Trim();
        return HtmlUrlPolicyEvaluator.ResolveUrl(
            candidate,
            context.Options.BaseUri,
            context.EffectiveResourcePolicy);
    }

    private static string NormalizeRawElement(IElement element, ConversionContext? context) {
        HtmlMarkdownExportOptions options = context?.Options ?? new HtmlMarkdownExportOptions();
        return HtmlNormalizer.NormalizePreparedElement(
            element,
            new HtmlNormalizationOptions {
                BaseUri = options.BaseUri,
                BaseElementBaseUri = options.BaseUri,
                UrlPolicy = options.UrlPolicy ?? HtmlUrlPolicy.CreateHyperlinkProfile(),
                ResourceUrlPolicy = options.ResourceUrlPolicy ?? options.UrlPolicy,
                Limits = new HtmlConversionLimits(),
                BodyContentsOnly = false,
                PreserveComments = true,
                PreserveSkippedElementMarkers = true,
                PreserveStyleElements = true,
                RemoveEventHandlerAttributes = true,
                CollapseTextWhitespace = false
            }, context?.CancellationToken ?? default);
    }

    private static string NormalizeBlockText(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return string.Empty;
        }

        return CollapseWhitespace(value!).Trim();
    }

    private static void ValidateInputLength(int inputLength, int? maxInputCharacters) {
        if (!maxInputCharacters.HasValue) {
            return;
        }

        if (maxInputCharacters.Value <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxInputCharacters), maxInputCharacters.Value, "MaxInputCharacters must be greater than zero.");
        }

        if (inputLength > maxInputCharacters.Value) {
            throw new OfficeLimitExceededException("markdown", "MaxInputCharacters", maxInputCharacters.Value, inputLength, $"Input exceeds MaxInputCharacters ({maxInputCharacters.Value}).");
        }
    }

    private static string RenderBlocksToMarkdown(IEnumerable<IMarkdownBlock> blocks) {
        var renderedBlocks = new List<string>();
        foreach (var block in blocks) {
            string rendered = block.RenderMarkdown().Trim();
            if (rendered.Length > 0) {
                renderedBlocks.Add(rendered);
            }
        }

        return string.Join("\n\n", renderedBlocks);
    }

    private static string CollapseWhitespace(string value) {
        var sb = new StringBuilder(value.Length);
        bool previousWhitespace = false;
        for (int i = 0; i < value.Length; i++) {
            char ch = value[i];
            bool isWhitespace = char.IsWhiteSpace(ch);
            if (isWhitespace) {
                if (!previousWhitespace) {
                    sb.Append(' ');
                }
                previousWhitespace = true;
            } else {
                sb.Append(ch);
                previousWhitespace = false;
            }
        }
        return sb.ToString();
    }

    private static string EscapeInlineText(string? value) {
        if (string.IsNullOrEmpty(value)) {
            return string.Empty;
        }

        var sb = new StringBuilder(value!.Length + 8);
        bool previousWhitespace = false;
        for (int i = 0; i < value.Length; i++) {
            char ch = value[i];
            if (char.IsWhiteSpace(ch)) {
                if (!previousWhitespace) {
                    sb.Append(' ');
                }
                previousWhitespace = true;
                continue;
            }

            previousWhitespace = false;
            switch (ch) {
                case '\\':
                case '`':
                case '*':
                case '_':
                case '[':
                case ']':
                case '|':
                    sb.Append('\\').Append(ch);
                    break;
                default:
                    sb.Append(ch);
                    break;
            }
        }

        return sb.ToString();
    }

    private static string EscapeLinkTarget(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return string.Empty;
        }

        var target = value!.Trim();
        return target
            .Replace(" ", "%20")
            .Replace("(", "%28")
            .Replace(")", "%29");
    }

    private static string WrapCode(string? value) {
        string code = value ?? string.Empty;
        int longestRun = 0;
        int currentRun = 0;
        for (int i = 0; i < code.Length; i++) {
            if (code[i] == '`') {
                currentRun++;
                if (currentRun > longestRun) {
                    longestRun = currentRun;
                }
            } else {
                currentRun = 0;
            }
        }

        string fence = new string('`', longestRun + 1);
        return fence + code + fence;
    }

    private static InlineSequence ParseInlines(string? markdown) {
        string normalized = NormalizeBlockText(markdown);
        if (normalized.Length == 0) {
            return new InlineSequence();
        }

        return MarkdownReader.ParseInlineText(normalized);
    }
}
