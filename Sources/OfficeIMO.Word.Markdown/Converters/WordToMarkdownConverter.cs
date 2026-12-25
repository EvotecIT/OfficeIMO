using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Markdown;

namespace OfficeIMO.Word.Markdown {
    /// <summary>
    /// IMPLEMENTATION GUIDELINES:
    /// 1. Read document content using OfficeIMO.Word API:
    ///    - document.Paragraphs for text content
    ///    - paragraph.Style to determine heading levels
    ///    - document.Lists for bullet/numbered lists
    ///    - document.Tables for tables
    /// 2. Convert OfficeIMO.Word elements to Markdown syntax:
    ///    - WordParagraphStyle.Heading1 -> # Heading
    ///    - WordParagraphStyle.Heading2 -> ## Heading
    ///    - Bold text -> **text**
    ///    - Italic text -> *text*
    ///    - Lists -> - item or 1. item
    ///    - Tables -> | col1 | col2 |
    /// 3. Check paragraph.IsListItem to identify list items
    /// 4. Use paragraph.Bold, paragraph.Italic for inline formatting
    /// </summary>
    internal partial class WordToMarkdownConverter {
        public MarkdownDocument ConvertToDocument(WordDocument document, WordMarkdownExportOptions options, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(document);
            options ??= new WordMarkdownExportOptions();
            using WordDocument? filled = document.CreateSnapshotWithPropertyFields();
            if (filled != null) document = filled;
            // Word prints no hidden text, so it isn't in the Markdown either.
            using WordDocument? visible = document.CreateSnapshotWithoutHiddenText();
            if (visible != null) {
                document = visible;
                ReportOmission(options, "Hidden Word text was left out of the Markdown, as Word leaves it out of print.", "HiddenText");
            }

            var markdown = MarkdownDocument.Create();
            Dictionary<string, string>? previousAnchors = _headingAnchorSlugs;
            _headingAnchorSlugs = null;
            try {
                // Table cells, running content and notes resolve list info per paragraph, and
                // each appended block would otherwise rebind the whole Markdown object tree.
                using (WordDocumentTraversal.UseListNumberingCatalog(document))
                using (markdown.DeferObjectTreeBinding())
                using (WordComplexFieldRunVisibility.BeginConversionScope())
                    BuildMarkdownDocument(document, markdown, options, cancellationToken);
            } finally {
                _headingAnchorSlugs = previousAnchors;
            }
            return markdown;
        }

        // Bookmarks on headings become the Markdown heading slugs, so in-document links keep resolving
        // after export (a Word bookmark "quick_start" on "Quick start" becomes "#quick-start").
        [ThreadStatic] private static Dictionary<string, string>? _headingAnchorSlugs;

        // The labels written as text ("1 ", "2.1 ", "Note: "), keyed by paragraph. A numbered heading stays a heading, with
        // Word's number before its text, and a list level whose label is only literal text has no Markdown list marker.
        private Lazy<Dictionary<OfficeXmlNode, string>> _writtenLabels = new(() => new());

        /// <summary>
        /// Gives paragraphs converted on their own, such as chunks, the labels they have in the whole document, which is
        /// numbered when the first of them asks for its label.
        /// </summary>
        internal void UseWrittenLabels(WordDocument document, CancellationToken cancellationToken) =>
            _writtenLabels = new(() => BuildWrittenLabels(WordDocumentTraversal.BuildResolvedListMarkers(document, cancellationToken)));

        private static Dictionary<OfficeXmlNode, string> BuildWrittenLabels(
            IReadOnlyDictionary<WordParagraph, WordDocumentTraversal.ResolvedListMarker> listMarkers) {
            var numbers = new Dictionary<OfficeXmlNode, string>();
            foreach (KeyValuePair<WordParagraph, WordDocumentTraversal.ResolvedListMarker> item in listMarkers) {
                WordDocumentTraversal.ResolvedListMarker marker = item.Value;
                if (!IsHeading(item.Key) && IsListItem(marker.Info)) continue;
                if (!marker.Info.MarkerVisible || string.IsNullOrEmpty(marker.Marker)) continue;
                // Word follows the number with a tab or a space unless its level says nothing.
                numbers[item.Key.Node()] = marker.Marker + (marker.Info.LevelSuffix == WordListLevelSuffix.Nothing ? string.Empty : " ");
            }
            return numbers;
        }

        /// <summary>Whether Markdown can show the paragraph as a list item. A level without a number or bullet has at most a literal label.</summary>
        private static bool IsListItem(WordDocumentTraversal.ListInfo info) =>
            info.MarkerVisible && (info.NumberFormat != WordNumberFormat.None || info.PictureBulletId.HasValue);

        private static bool IsHeading(WordParagraph paragraph) =>
            paragraph.Style.HasValue && WordHeadingStyleMapper.GetLevelForHeadingStyle(paragraph.Style.Value) > 0;

        /// <summary>The label Word draws before a numbered heading or a paragraph with a literal label, followed by its separator, or null.</summary>
        private string? GetWrittenLabel(WordParagraph paragraph) =>
            _writtenLabels.Value.TryGetValue(paragraph.Node(), out string? number) ? number : null;

        // A label is literal text: one with "<" or "&" would otherwise read as HTML or a character reference.
        private static bool HoldsHtmlSyntax(string label) => label.IndexOfAny(['<', '&']) >= 0;

        private static IMarkdownInline CreateLabelInline(string label) =>
            HoldsHtmlSyntax(label) ? new DecodedHtmlEntityTextRun(label) : new MarkdownTextRun(label);

        /// <summary>Writes a label as <see cref="CreateLabelInline"/>'s inline is written at the start of a heading or of a block.</summary>
        private static string RenderLabel(string? label, bool startsBlock) =>
            label != null && HoldsHtmlSyntax(label) ? MarkdownEscaper.EscapeLiteralText(label)
                : startsBlock ? MarkdownEscaper.EscapeTextAndLineStarts(label) : MarkdownEscaper.EscapeText(label);

        private static Dictionary<string, string> BuildHeadingAnchorSlugs(WordDocument document,
            IReadOnlyDictionary<OfficeXmlNode, string> headingNumbers) {
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            var registry = MarkdownSlug.CreateRegistry();
            OfficeXmlNode body = document.MainBodyNode();
            if (body.IsNone) return map;
            foreach (OfficeXmlNode paragraph in body.ModelDescendants("p")) {
                string? styleId = paragraph.ModelChild("pPr").ModelChild("pStyle").WVal();
                if (document.GetHeadingLevel(styleId) == 0) continue;
                // Headings inside table cells are not Markdown headings, so they take no slug.
                if (paragraph.Ancestor(WordXml.W, "tc").Exists) continue;
                string? number = headingNumbers.TryGetValue(paragraph, out string? found) ? found : null;
                string text = (number + string.Concat(paragraph.ModelDescendants("t").Select(item => item.InnerText))).Trim();
                if (text.Length == 0) continue;
                string slug = MarkdownSlug.Generate(text, MarkdownHeadingIdentifierStyle.OfficeIMO, registry);
                foreach (OfficeXmlNode bookmark in paragraph.ModelDescendants("bookmarkStart")) {
                    string? name = bookmark.WAttr("name");
                    if (!string.IsNullOrEmpty(name) && !map.ContainsKey(name!)) map[name!] = slug;
                }
            }
            return map;
        }

        /// <summary>Returns the Markdown link target for a Word hyperlink, including in-document bookmark links.</summary>
        internal static string? GetHyperlinkTarget(WordHyperlink? hyperlink) {
            if (hyperlink == null) return null;
            if (hyperlink.Uri != null) return BuildHyperlinkUrl(hyperlink.Uri);
            string? anchor = hyperlink.Anchor;
            if (string.IsNullOrWhiteSpace(anchor)) return null;
            return "#" + (_headingAnchorSlugs != null && _headingAnchorSlugs.TryGetValue(anchor!, out var slug) ? slug : anchor);
        }

        private static string NormalizeMarkdownLineEndings(string markdown) {
            return string.IsNullOrEmpty(markdown)
                ? string.Empty
                : markdown.Replace("\r\n", "\n").TrimEnd('\n');
        }
    }
}
