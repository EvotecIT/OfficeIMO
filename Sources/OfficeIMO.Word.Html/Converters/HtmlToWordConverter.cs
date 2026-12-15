using AngleSharp;
using AngleSharp.Css;
using AngleSharp.Css.Dom;
using AngleSharp.Css.Parser;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using AngleSharp.Io;
using OfficeIMO.Html;
using OfficeIMO.Internal;
using OfficeIMO.OpenXml.Internal;
using System.Collections.Concurrent;
using System.Net;
using System.Security.Cryptography;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word.Html {
    /// <summary>
    /// IMPLEMENTATION GUIDELINES:
    /// 1. Use OfficeIMO.Word API methods instead of direct OpenXML manipulation
    /// 2. If OfficeIMO.Word API lacks needed functionality:
    ///    a. First check if similar functionality exists in OfficeIMO.Word
    ///    b. Consider adding new methods to OfficeIMO.Word API (in the main project)
    ///    c. Only use OpenXML directly as last resort for complex scenarios
    /// 3. Reuse existing OfficeIMO.Word helper methods and converters
    /// 4. Follow existing patterns in OfficeIMO.Word for consistency
    /// </summary>
    internal partial class HtmlToWordConverter {
        private readonly Dictionary<string, string[]> _footnoteMap = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string[]> _endnoteMap = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, HtmlCommentInfo> _commentMap = new(StringComparer.OrdinalIgnoreCase);
        // The first run each exported comment range covers, by Word comment id, until its comment is added.
        private readonly Dictionary<string, OfficeXmlNode> _commentRangeStarts = new(StringComparer.Ordinal);
        // Exported ids of renamed bookmarks, to their Word names.
        private readonly Dictionary<string, string> _renamedBookmarks = new(StringComparer.Ordinal);
        private readonly HashSet<string> _unsupportedCssDiagnosticKeys = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<IElement> _processedRadioInputs = new();
        private readonly List<ICssStyleRule> _cssRules = new();
        private readonly CssParser _cssParser = new();
        // Image relationships belong to a document story (body, header, or footer).
        // Reuse within one story only; a blip id copied into another part is invalid.
        private readonly Dictionary<OfficeXmlNode, Dictionary<string, WordImage>> _imageCache = new();
        private readonly Dictionary<WordImage, (double Width, double Height)> _unscaledImageSizes = new();
        private readonly Dictionary<IElement, double> _computedFontSizePixels = new();
        private readonly HashSet<IElement> _materializedRoleTableElements = new();
        private readonly Dictionary<IElement, CssStyleMapper.CssProperties> _computedBoxStyles = new();
        private readonly Dictionary<IElement, CssStyleMapper.CssProperties> _inlineStyles = new();
        private readonly Dictionary<IElement, HashSet<string>> _injectedInheritedCssProperties = new();
        private readonly Dictionary<IElement, string?> _ancestorBlockBackgrounds = new();
        private readonly Dictionary<OfficeXmlNode, int?> _tableCellContentWidths = new();
        internal int InlineStyleParseCount { get; private set; }
        internal int TableBackgroundParseCount { get; private set; }
        private readonly Dictionary<IElement, bool> _directionAttributeOverrides = new();
        private readonly Dictionary<OfficeXmlNode, int> _tableContainerHorizontalSpacing = new();
        private readonly ConcurrentDictionary<string, byte[]> _remoteImageBytesCache = new(StringComparer.Ordinal);
        private readonly ConcurrentDictionary<string, Exception> _remoteImageFailureCache = new(StringComparer.Ordinal);
        private readonly Dictionary<string, WordParagraphStyles> _cssClassStyles = new(StringComparer.OrdinalIgnoreCase);
        // A converter instance is scoped to one conversion. Keeping parsed sheets here avoids
        // retaining attacker-controlled stylesheet identities for the lifetime of the process.
        private readonly Dictionary<string, ICssStyleRule[]> _stylesheetCache = new(StringComparer.OrdinalIgnoreCase);
        private IBrowsingContext? _context;
        private int _suppressAutoLinksDepth;
        private int _figureSequence;
        private bool _pendingTopBookmark;
        private CancellationToken _cancellationToken = CancellationToken.None;
        private TimeSpan? _resourceTimeout;
        private long _imageBytesUsed;
        private long _remoteImageBytesFetched;
        private long _cssBytesUsed;
        private double _rootFontSizePixels = 16d;
        private HtmlCssProcessingBudget _cssProcessingBudget = new HtmlCssProcessingBudget(null);
        private HtmlWordExportOptions _options = new HtmlWordExportOptions();
        private static readonly Regex _classRegex = new(@"\.([a-zA-Z0-9_-]+)", RegexOptions.Compiled);
        private static readonly HashSet<string> _blockTags = new(StringComparer.OrdinalIgnoreCase) {
            "p", "div", "section", "article", "aside", "nav", "header", "footer", "main",
            "table", "thead", "tbody", "tfoot", "tr", "td", "th",
            "ul", "ol", "li", "pre", "code", "blockquote", "figure", "figcaption",
            "h1", "h2", "h3", "h4", "h5", "h6", "address", "hr", "dd", "dt"
        };
        internal async Task<WordDocument> ConvertAsync(IHtmlDocument document, HtmlWordExportOptions options, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(document);
            options ??= new HtmlWordExportOptions();
            await PrepareImportAsync(document, options, cancellationToken).ConfigureAwait(false);

            var wordDoc = WordDocument.Create(new WordCreateOptions { Theme = options.Theme });
            try {
                PrepareDocumentStyles(wordDoc, options);
                if (!string.IsNullOrEmpty(options.FontFamily)) {
                    var resolved = ResolveFontFamily(options.FontFamily) ?? options.FontFamily;
                    wordDoc.Settings.FontFamily = resolved;
                }
                ApplyDocumentMetadata(wordDoc, document);

                if (options.DefaultPageSize.HasValue) {
                    wordDoc.PageSetup.Size.PageSize = options.DefaultPageSize.Value;
                }
                if (options.DefaultOrientation.HasValue) {
                    wordDoc.PageSetup.Orientation = options.DefaultOrientation.Value;
                }

                ApplyPageDefaults(wordDoc, document, options);
                // The page color is CSS formatting too; without the text colors it could leave text unreadable.
                if (!options.IgnoreCssFormatting) {
                    ApplyDocumentCanvasBackground(wordDoc, document);
                }

                var section = wordDoc.Sections.First();
                var listStack = new Stack<WordList>();
                WordList? headingList = options.SupportsHeadingNumbering ? wordDoc.AddList(WordListStyle.Headings111) : null;
                if (document.Body != null) {
                    cancellationToken.ThrowIfCancellationRequested();
                    IElement htmlBody = document.Body;
                    // Styling each heading would otherwise rescan the whole body for a table of contents,
                    // and each new list would scan every numbering definition for free ids.
                    wordDoc.RunWithDeferredHeadingModified(() => {
                        using (wordDoc.UseNumberingIdCache()) {
                            ProcessNode(htmlBody, wordDoc, section, options, null, listStack, new TextFormatting(), null, null, headingList);
                        }
                    });
                }

                cancellationToken.ThrowIfCancellationRequested();
                InsertTopBookmarkIfNeeded(wordDoc);
                ApplyDefaultParagraphStyle(wordDoc, wordDoc.BodyNode().Children().ToList());
                ResolveFontRelativeLineHeights();
                return wordDoc;
            } catch {
                wordDoc.Dispose();
                throw;
            }
        }

        internal async Task<IReadOnlyList<WordElement>> AddHtmlToBodyAsync(WordDocument doc, WordSection section, IHtmlDocument document, HtmlWordExportOptions options, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(document);
            options ??= new HtmlWordExportOptions();
            await PrepareImportAsync(document, options, cancellationToken).ConfigureAwait(false);
            OfficeXmlNode body = doc.BodyNode();
            if (body.IsNone) throw new InvalidOperationException("The document body is unavailable.");
            OfficeXmlNode[] existingBlocks = CaptureImportBlocks(doc, body);
            PrepareDocumentStyles(doc, options);
            ApplyDocumentMetadata(doc, document);

            var listStack = new Stack<WordList>();
            WordList? headingList = options.SupportsHeadingNumbering ? doc.AddList(WordListStyle.Headings111) : null;
            if (document.Body != null) {
                cancellationToken.ThrowIfCancellationRequested();
                IElement htmlBody = document.Body;
                doc.RunWithDeferredHeadingModified(() => {
                    using (doc.UseNumberingIdCache()) {
                        ProcessNode(htmlBody, doc, section, options, null, listStack, new TextFormatting(), null, null, headingList);
                    }
                });
            }
            InsertTopBookmarkIfNeeded(doc);
            return ProjectImportedBlocks(doc, doc.BodyNode(), existingBlocks, cancellationToken);
        }

        internal async Task<IReadOnlyList<WordElement>> AddHtmlToHeaderAsync(WordDocument doc, WordSection section, WordHeader header, IHtmlDocument document, HtmlWordExportOptions options, CancellationToken cancellationToken = default) {
            return await AddHtmlToHeaderFooterAsync(doc, section, header, document, options, cancellationToken).ConfigureAwait(false);
        }

        internal async Task<IReadOnlyList<WordElement>> AddHtmlToFooterAsync(WordDocument doc, WordSection section, WordFooter footer, IHtmlDocument document, HtmlWordExportOptions options, CancellationToken cancellationToken = default) {
            return await AddHtmlToHeaderFooterAsync(doc, section, footer, document, options, cancellationToken).ConfigureAwait(false);
        }

        private async Task<IReadOnlyList<WordElement>> AddHtmlToHeaderFooterAsync(WordDocument doc, WordSection section, WordHeaderFooter headerFooter, IHtmlDocument document, HtmlWordExportOptions options, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(document);
            options ??= new HtmlWordExportOptions();
            await PrepareImportAsync(document, options, cancellationToken).ConfigureAwait(false);
            OfficeXmlNode[] existingBlocks = CaptureImportBlocks(doc, headerFooter.Node());
            PrepareDocumentStyles(doc, options);
            ApplyDocumentMetadata(doc, document);

            var listStack = new Stack<WordList>();
            WordList? headingList = options.SupportsHeadingNumbering ? headerFooter.AddList(WordListStyle.Headings111) : null;
            if (document.Body != null) {
                cancellationToken.ThrowIfCancellationRequested();
                ProcessNode(document.Body, doc, section, options, null, listStack, new TextFormatting(), null, headerFooter, headingList);
            }
            return ProjectImportedBlocks(doc, headerFooter.Node(), existingBlocks, cancellationToken);
        }

        internal async Task<IReadOnlyList<WordElement>> AddHtmlToTableCellAsync(
            WordTableCell cell,
            IHtmlDocument document,
            HtmlWordExportOptions options,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(cell);
            ArgumentNullException.ThrowIfNull(document);
            options ??= new HtmlWordExportOptions();
            await PrepareImportAsync(document, options, cancellationToken).ConfigureAwait(false);

            WordDocument doc = cell.Document;
            OfficeXmlNode[] existingBlocks = CaptureImportBlocks(doc, cell.Node());
            IReadOnlyList<WordParagraph> paragraphs = cell.Paragraphs;
            WordParagraph? placeholder = paragraphs.Count == 1 && IsReplaceableEmptyCellParagraph(paragraphs[0])
                ? paragraphs[0]
                : null;
            PrepareDocumentStyles(doc, options);
            _insertionCell = doc.TrackRetainedNode(cell.Node());
            ApplyDocumentMetadata(doc, document);
            WordSection section = doc.Sections.First();
            var listStack = new Stack<WordList>();
            WordList? headingList = options.SupportsHeadingNumbering ? cell.AddList(WordListStyle.Headings111) : null;
            if (document.Body != null) {
                cancellationToken.ThrowIfCancellationRequested();
                ProcessNode(
                    document.Body,
                    doc,
                    section,
                    options,
                    null,
                    listStack,
                    new TextFormatting(),
                    cell,
                    headingList: headingList);
            }
            InsertTopBookmarkIfNeeded(doc);
            // Top-level inline HTML can fill the initial paragraph in place. Block HTML
            // replaces it instead; native identity handles that without a count offset.
            OfficeXmlNode target = cell.Node();
            OfficeXmlNode reused = placeholder != null && placeholder.Node().Parent == target &&
                !IsReplaceableEmptyCellParagraph(placeholder) ? placeholder.Node() : default;
            return ProjectImportedBlocks(doc, target, existingBlocks, cancellationToken, reused);
        }

        private static OfficeXmlNode[] CaptureImportBlocks(WordDocument doc, OfficeXmlNode container) =>
            container.Elements().Select(doc.TrackRetainedNode).ToArray();

        private IReadOnlyList<WordElement> ProjectImportedBlocks(WordDocument doc, OfficeXmlNode container,
            OfficeXmlNode[] existingBlocks, CancellationToken cancellationToken, OfficeXmlNode reused = default) {
            var existing = new HashSet<OfficeXmlNode>(existingBlocks.Select(doc.ReadRetainedNode));
            OfficeXmlNode[] generated = container.Elements().Where(block => block == reused || !existing.Contains(block))
                .Select(doc.TrackRetainedNode).ToArray();
            ApplyDefaultParagraphStyle(doc, generated);
            ResolveFontRelativeLineHeights();
            return WordConverterNodes.WrapBlockElements(doc, generated.Select(doc.ReadRetainedNode).ToArray(), cancellationToken);
        }

        private async Task PrepareImportAsync(
            IHtmlDocument document,
            HtmlWordExportOptions options,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            ValidateResourceConcurrency(options);
            _cancellationToken = cancellationToken;
            _resourceTimeout = options.ResourceTimeout;
            _options = options;
            _useCanonicalLayerCascade = document.QuerySelector("style[data-officeimo-theme]") != null;
            _cssProcessingBudget = new HtmlCssProcessingBudget(options.Limits);
            _context = document.Context;
            ValidateDocumentLimits(document, options);

            _footnoteMap.Clear();
            _endnoteMap.Clear();
            _commentMap.Clear();
            _commentRangeStarts.Clear();
            _renamedBookmarks.Clear();
            _unsupportedCssDiagnosticKeys.Clear();
            _processedRadioInputs.Clear();
            _cssRules.Clear();
            _imageCache.Clear();
            _unscaledImageSizes.Clear();
            _computedFontSizePixels.Clear();
            _injectedInheritedCssProperties.Clear();
            _ownAlignmentParagraphs.Clear();
            _materializedRoleTableElements.Clear();
            _computedBoxStyles.Clear();
            _inlineStyles.Clear();
            _ancestorBlockBackgrounds.Clear();
            _tableCellContentWidths.Clear();
            InlineStyleParseCount = 0;
            TableBackgroundParseCount = 0;
            _remoteResourceCookies = null;
            _remoteImageBytesCache.Clear();
            _remoteImageFailureCache.Clear();
            _cssClassStyles.Clear();
            _stylesheetCache.Clear();
            _pageStylesheets.Clear();
            _pendingTopBookmark = false;
            _figureSequence = 0;
            _imageBytesUsed = 0;
            _remoteImageBytesFetched = 0;
            _cssBytesUsed = 0;
            ResetAccessibilityDiagnosticsState();

            await LoadConfiguredStylesheetsAsync(document, options, cancellationToken).ConfigureAwait(false);
            await LoadHeadStylesheetsAsync(document, cancellationToken).ConfigureAwait(false);
            await LoadBodyStylesheetsAsync(document, cancellationToken).ConfigureAwait(false);
            MaterializeLayeredCascade(document);
            _rootFontSizePixels = ResolveRootFontSizePixels(document.DocumentElement);
            _computedFontSizePixels[document.DocumentElement] = _rootFontSizePixels;
            // Resolve selectors against the original ARIA subtree before its structural
            // elements become native table elements for the Word importer.
            WordHtmlConverterExtensions.NormalizeRoleTables(
                document, options.ConversionReport, ApplyCssToElement,
                _materializedRoleTableElements, RegisterNativeRoleTableElement);
            await PrefetchRemoteImagesAsync(document, options, cancellationToken).ConfigureAwait(false);
            CaptureNoteSections(document, cancellationToken);
            CaptureCommentSections(document, cancellationToken);
            CaptureRenamedBookmarks(document);
        }

        private void RegisterNativeRoleTableElement(IElement source, IElement native) {
            _materializedRoleTableElements.Add(native);
            _computedFontSizePixels[native] = ResolveComputedFontSizePixels(source);
            if (_injectedInheritedCssProperties.TryGetValue(source, out HashSet<string>? injected)) {
                _injectedInheritedCssProperties[native] = new HashSet<string>(injected, StringComparer.OrdinalIgnoreCase);
            }
        }

        private static void ValidateResourceConcurrency(HtmlWordExportOptions options) {
            if (options.MaxDecodedImagePixels <= 0) throw new ArgumentOutOfRangeException(nameof(options.MaxDecodedImagePixels));
            if (options.MaxConcurrentResourceLoads <= 0) {
                throw new ArgumentOutOfRangeException(
                    nameof(options.MaxConcurrentResourceLoads),
                    "Maximum concurrent resource loads must be positive.");
            }
        }

    }
}
