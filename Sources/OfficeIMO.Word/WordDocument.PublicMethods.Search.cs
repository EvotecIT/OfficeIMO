using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;
using OfficeIMO.Internal;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// This method will combine identical runs in a paragraph.
        /// This is useful when you have a paragraph with multiple runs of the same style, that Microsoft Word creates.
        /// This feature is *EXPERIMENTAL* and may not work in all cases.
        /// It may impact on how your document looks like, please do extensive testing before using this feature.
        /// </summary>
        /// <returns></returns>
        public int CleanupDocument(WordDocumentCleanupOptions options = WordDocumentCleanupOptions.All) {
            int count = 0;
            WordPartView? main = WordPackageView.For(this).Main;
            if (main == null) return count;
            CleanStory(main.RootNamed(WordXml.W, "document").WChild("body"));
            foreach (WordPartView story in main.Parts(WordPackageView.HeaderRelationshipType)
                .Concat(main.Parts(WordPackageView.FooterRelationshipType))) CleanStory(story.Root);
            if (count != 0) _ownedModel?.MarkChanged();
            return count;

            void CleanStory(OfficeXmlNode story) {
                foreach (OfficeXmlNode paragraph in story.DescendantElements(excludeUnknownContent: true).ToArray()) {
                    if (paragraph.Is(WordXml.W, "p")) count += CleanupParagraph(paragraph, options);
                }
            }
        }

        /// <summary>
        /// Finds text in the body, body tables, all section headers and footers, and ordinary footnotes and endnotes.
        /// </summary>
        /// <param name="text">Text to find, or a regular expression when <see cref="OfficeTextSearchOptions.MatchMode"/> asks for one.</param>
        /// <param name="options">Comparison settings. <c>null</c> matches ordinally, ignoring case, inside or across words.</param>
        /// <returns>The paragraphs containing matches, grouped by document part, and the total match count.</returns>
        /// <remarks>
        /// A match may span runs within a paragraph. Without <see cref="OfficeTextSearchOptions.WholeWords"/>, a match may
        /// also continue into the next paragraph of the same part; its result entry is the paragraph where it starts.
        /// With <see cref="OfficeTextSearchOptions.WholeWords"/>, each match lies within one paragraph.
        /// A regular-expression match always lies within one paragraph.
        /// A shared header or footer is searched once under its first referenced role.
        /// </remarks>
        public WordSearchResult Find(string text, OfficeTextSearchOptions? options = null) => FindInScope(text, options, null);

        internal WordSearchResult FindInScope(string text, OfficeTextSearchOptions? options, WordSection? section) {
            OfficeTextSearch.ValidateSearchText(text, nameof(text));
            if (OfficeTextSearch.IsRegularExpression(options)) return FindInScope(OfficeTextSearch.CreateRegex(text, options, options!.WholeWords), section);
            var result = new WordSearchResult(() => FindTextRanges(text, options, section));
            StringComparison comparison = OfficeTextSearch.GetComparison(options);
            bool wholeWords = options?.WholeWords == true;
            int count = 0;
            ForEachSearchScope((paragraphs, destination) =>
                destination!.AddRange(ReplaceText(paragraphs, text, string.Empty, ref count, false, comparison, wholeWords)), result, section);
            result.MatchCount = count;
            return result;
        }

        /// <summary>
        /// Finds text matching a regular expression in the body, body tables, all section headers and footers, and ordinary footnotes and endnotes.
        /// </summary>
        /// <param name="pattern">Regular expression applied to each paragraph's text. Its own options control case and boundaries.</param>
        /// <returns>The paragraphs containing matches, grouped by document part, and the total match count.</returns>
        /// <remarks>
        /// Each match lies within one paragraph and may span multiple runs.
        /// A shared header or footer is searched once under its first referenced role.
        /// </remarks>
        public WordSearchResult Find(Regex pattern) => FindInScope(pattern, null);

        internal WordSearchResult FindInScope(Regex pattern, WordSection? section) {
            ArgumentNullException.ThrowIfNull(pattern);

            var result = new WordSearchResult(() => FindRegexRanges(pattern, section).Select(match => match.Range).ToList());
            ForEachSearchScope((paragraphs, destination) => result.FindRegex(paragraphs, pattern, destination!), result, section);
            return result;
        }

        /// <summary>
        /// Replaces text in the body, body tables, all section headers and footers, and ordinary footnotes and endnotes.
        /// </summary>
        /// <param name="text">Text to find, or a regular expression when <see cref="OfficeTextSearchOptions.MatchMode"/> asks for one.</param>
        /// <param name="replacement">Replacement text; <c>null</c> removes each match. In regular-expression mode it may refer to groups, such as <c>$1</c>.</param>
        /// <param name="options">Comparison settings. <c>null</c> matches ordinally, ignoring case, inside or across words,
        /// in document text only. Pass <see cref="WordTextSearchOptions"/> to also replace hyperlink properties.</param>
        /// <returns>The number of replaced matches, including matches in the selected hyperlink properties.</returns>
        /// <remarks>
        /// A match may span runs within a paragraph.
        /// Without <see cref="OfficeTextSearchOptions.WholeWords"/>, a match continuing into the next paragraph joins
        /// those paragraphs. With <see cref="OfficeTextSearchOptions.WholeWords"/>, each match lies within one paragraph.
        /// A regular-expression match lies within one paragraph and follows <see cref="ReplaceAll(Regex, string)"/>.
        /// Hyperlink display text is document text; addresses, anchors and screen tips are replaced only when
        /// <see cref="WordTextSearchOptions"/> selects them.
        /// </remarks>
        public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
            OfficeTextSearch.ValidateSearchText(text, nameof(text));
            StringComparison comparison = OfficeTextSearch.GetComparison(options);
            bool wholeWords = options?.WholeWords == true;
            int count = 0;
            if (OfficeTextSearch.IsRegularExpression(options)) {
                count = ReplaceAll(OfficeTextSearch.CreateRegex(text, options, wholeWords), replacement ?? string.Empty);
            } else if (wholeWords || !TryFindAndReplaceInSimpleTextNodes(text, replacement, comparison, out count)) {
                count = 0;
                ForEachSearchScope((paragraphs, _) => ReplaceText(paragraphs, text, replacement, ref count, true, comparison, wholeWords), null);
            }
            if (options is WordTextSearchOptions word && (word.IncludeHyperlinkAddresses || word.IncludeHyperlinkAnchors || word.IncludeHyperlinkTooltips)) {
                count += ReplaceInHyperlinks(text, replacement ?? string.Empty, word);
            }
            return count;
        }

        private int ReplaceInHyperlinks(string text, string replacement, WordTextSearchOptions options) {
            int count = 0;
            // Every story the text search covers, so a header, footer, note or nested-table link follows a renamed bookmark too.
            var paragraphs = new HashSet<OfficeXmlNode>();
            var hyperlinks = new List<WordHyperlink>();
            ForEachSearchScope((scope, _) => {
                foreach (WordParagraph paragraph in scope) {
                    if (paragraphs.Add(paragraph.ParagraphNode)) hyperlinks.AddRange(WordHyperlink.EnumerateParagraphLinks(this, paragraph.ParagraphNode));
                }
            }, null);
            foreach (WordHyperlink hyperlink in hyperlinks) {
                if (options.IncludeHyperlinkAnchors && hyperlink.Anchor is { } anchor) {
                    int found = 0;
                    string updated = OfficeTextSearch.Replace(anchor, text, replacement, options, ref found);
                    if (found > 0) { hyperlink.Anchor = updated; count += found; }
                }
                if (options.IncludeHyperlinkTooltips && hyperlink.Tooltip is { } tooltip) {
                    int found = 0;
                    string updated = OfficeTextSearch.Replace(tooltip, text, replacement, options, ref found);
                    if (found > 0) { hyperlink.Tooltip = updated; count += found; }
                }
                if (options.IncludeHyperlinkAddresses && hyperlink.Uri is { } uri) {
                    int found = 0;
                    string updated = OfficeTextSearch.Replace(uri.OriginalString, text, replacement, options, ref found);
                    // A replacement that no longer forms a URI would break the relationship, so that address keeps its target.
                    if (found > 0 && Uri.TryCreate(updated, UriKind.RelativeOrAbsolute, out Uri? target)) { hyperlink.Uri = target; count += found; }
                }
            }
            if (options.IncludeHyperlinkAnchors) {
                foreach (WordBookmark bookmark in Bookmarks) {
                    if (bookmark.Name is not { } name) continue;
                    int found = 0;
                    string updated = OfficeTextSearch.Replace(name, text, replacement, options, ref found);
                    if (found > 0) { bookmark.Name = updated; count += found; }
                }
            }
            return count;
        }

        private bool TryFindAndReplaceInSimpleTextNodes(
            string textToFind,
            string textToReplace,
            StringComparison stringComparison,
            out int count) {
            count = 0;
            string replacement = textToReplace ?? string.Empty;
            if (string.IsNullOrEmpty(textToFind) ||
                replacement.IndexOf('\r') >= 0 ||
                replacement.IndexOf('\n') >= 0 ||
                replacement.IndexOf('\t') >= 0) {
                return false;
            }

            WordPartView? main = WordPackageView.For(this).Main;
            OfficeXmlNode body = main?.RootNamed(WordXml.W, "document").WChild("body") ?? default;
            if (body.IsNone || main!.Relationships.Any(relationship => relationship.Type is
                    WordPackageView.HeaderRelationshipType or WordPackageView.FooterRelationshipType) ||
                Notes(main, WordPackageView.FootnotesRelationshipType, "footnote").Any() ||
                Notes(main, WordPackageView.EndnotesRelationshipType, "endnote").Any()) {
                return false;
            }

            // Template fills call this once per field, so the text read for one field serves the next ones.
            SimpleBodyText? text = _simpleBodyText;
            if (text == null || !text.IsCurrent(body)) {
                _simpleBodyText = text = SimpleBodyText.TryRead(body);
                if (text == null) return false;
            }
            List<OfficeXmlNode> nodes = text.Nodes;
            List<string> values = text.Values;
            try {
                if (HasCrossParagraphMatch(values, textToFind, stringComparison)) return false;

                StringBuilder builder = t_replacementBuilder ??= new StringBuilder();
                for (int index = 0; index < nodes.Count; index++) {
                    string value = values[index];
                    int found = value.IndexOf(textToFind, stringComparison);
                    if (found < 0) continue;
                    builder.Clear();
                    int start = 0;
                    while (found >= 0) {
                        builder.Append(value, start, found - start).Append(replacement);
                        count++;
                        start = found + textToFind.Length;
                        found = start < value.Length ? value.IndexOf(textToFind, start, stringComparison) : -1;
                    }
                    builder.Append(value, start, value.Length - start);
                    string updated = builder.ToString();
                    OfficeXmlNode node = nodes[index];
                    node.SetInnerText(updated);
                    if (updated.Length > 0 &&
                        (char.IsWhiteSpace(updated[0]) || char.IsWhiteSpace(updated[updated.Length - 1]))) {
                        node.SetAttribute(WordXml.Xml, "space", "preserve");
                    }
                    values[index] = WordParagraph.ReadVisibleText(node);
                }
                text.MarkCurrent();
                if (count > 0) _ownedModel?.MarkChanged();
                return true;
            } finally {
                if (nodes.Count > SimpleBodyText.MaximumKeptNodes) _simpleBodyText = null;
                if (t_replacementBuilder?.Capacity > 4096) t_replacementBuilder = null;
            }
        }

        [ThreadStatic] private static StringBuilder? t_replacementBuilder;

        // Dropped when the document is saved or disposed.
        private SimpleBodyText? _simpleBodyText;

        /// <summary>The text nodes of a body that holds nothing but plain paragraphs, and the visible text of each.</summary>
        private sealed class SimpleBodyText {
            // The text of a larger body is read again for each call instead of being held between them.
            internal const int MaximumKeptNodes = 20_000;
            private readonly OfficeXmlNode _body;
            private int _version;

            private SimpleBodyText(OfficeXmlNode body) {
                _body = body;
                MarkCurrent();
            }

            internal List<OfficeXmlNode> Nodes { get; } = new();
            internal List<string> Values { get; } = new();

            internal bool IsCurrent(OfficeXmlNode body) => _body == body && _version == body.Tree!.Version;

            internal void MarkCurrent() => _version = _body.Tree!.Version;

            internal static SimpleBodyText? TryRead(OfficeXmlNode body) {
                if (body.Tree == null) return null;
                var text = new SimpleBodyText(body);
                foreach (OfficeXmlNode child in body.SelectedChildren()) {
                    if (child.Is(WordXml.W, "p")) {
                        if (!TryCollectSimpleTextNodes(child, text.Nodes)) return null;
                    } else if (!child.Is(WordXml.W, "sectPr")) {
                        return null;
                    }
                }
                text.Values.Capacity = text.Nodes.Count;
                foreach (OfficeXmlNode node in text.Nodes) text.Values.Add(WordParagraph.ReadVisibleText(node));
                return text;
            }
        }

        private static bool TryCollectSimpleTextNodes(OfficeXmlNode paragraph, List<OfficeXmlNode> nodes) {
            foreach (OfficeXmlNode run in paragraph.SelectedChildren()) {
                if (run.Is(WordXml.W, "pPr")) continue;
                if (!run.Is(WordXml.W, "r")) return false;
                foreach (OfficeXmlNode child in run.SelectedChildren()) {
                    if (child.Is(WordXml.W, "t")) nodes.Add(child);
                    else if (!child.Is(WordXml.W, "rPr")) return false;
                }
            }
            return true;
        }

        private static IEnumerable<OfficeXmlNode> Notes(WordPartView? main, string partType, string noteName) =>
            (main?.FirstPart(partType)?.Root ?? default).WElements(noteName).Where(WordNoteResolver.IsOrdinary);

        /// <summary>
        /// Replaces text within the supplied paragraphs, such as the paragraphs of one table cell.
        /// </summary>
        /// <param name="paragraphs">Paragraphs to search, in document order.</param>
        /// <param name="text">Text to find.</param>
        /// <param name="replacement">Replacement text; <c>null</c> removes each match.</param>
        /// <param name="options">Comparison settings. <c>null</c> matches ordinally, ignoring case, inside or across words.</param>
        /// <returns>The number of replaced matches.</returns>
        /// <remarks>Matching follows <see cref="ReplaceAll(string, string, OfficeTextSearchOptions?)"/>, limited to <paramref name="paragraphs"/>.</remarks>
        internal static int ReplaceAll(IReadOnlyList<WordParagraph> paragraphs, string text, string replacement, OfficeTextSearchOptions? options = null) {
            ArgumentNullException.ThrowIfNull(paragraphs);
            int count = 0;
            if (OfficeTextSearch.IsRegularExpression(options)) {
                Regex pattern = OfficeTextSearch.CreateRegex(text, options, options!.WholeWords);
                string evaluated = replacement ?? string.Empty;
                // Run handles of one paragraph share its text, so each paragraph is matched once across all of its runs.
                var matches = new List<(WordRange Range, Match Match)>();
                var seen = new HashSet<OfficeXmlNode>();
                foreach (WordParagraph? paragraph in paragraphs) {
                    if (paragraph == null) continue;
                    OfficeXmlNode node = paragraph.ParagraphNode;
                    if (node.IsNone || !seen.Add(node)) continue;
                    WordTextMap map = WordTextMap.Build(node);
                    foreach (Match match in pattern.Matches(map.Text)) {
                        if (match.Length == 0) continue;
                        matches.Add((new WordRange(paragraph._document, node, match.Index, node, match.Index + match.Length), match));
                    }
                }
                foreach (var (range, _) in matches) range.ValidateReplace();
                // Replacing from the end keeps the offsets of earlier matches in the same paragraph unchanged.
                for (int index = matches.Count - 1; index >= 0; index--) {
                    matches[index].Range.Replace(matches[index].Match.Result(evaluated));
                }
                return matches.Count;
            }
            ReplaceText(paragraphs, text, replacement, ref count, true, OfficeTextSearch.GetComparison(options), options?.WholeWords == true);
            return count;
        }

        /// <summary>
        /// Replace text inside each paragraph
        /// </summary>
        /// <param name="paragraphs"></param>
        /// <param name="oldText"></param>
        /// <param name="newText"></param>
        /// <param name="count"></param>
        /// <param name="replace"></param>
        /// <param name="stringComparison"></param>
        /// <param name="wholeWords">Requires word boundaries and keeps each match within one paragraph.</param>
        /// <returns></returns>
        private static List<WordParagraph> ReplaceText(IReadOnlyList<WordParagraph> paragraphs, string oldText, string? newText, ref int count, bool replace, StringComparison stringComparison, bool wholeWords) {
            OfficeTextSearch.ValidateSearchText(oldText, "text");
            newText ??= string.Empty;
            List<WordParagraph> foundParagraphs = new List<WordParagraph>();
            string[] paragraphTexts = new string[paragraphs.Count];
            for (int index = 0; index < paragraphs.Count; index++) {
                paragraphTexts[index] = paragraphs[index]?.Text ?? string.Empty;
            }
            if (wholeWords || !HasCrossParagraphMatch(paragraphTexts, oldText, stringComparison)) {
                for (int index = 0; index < paragraphs.Count; index++) {
                    WordParagraph? paragraph = paragraphs[index];
                    if (paragraph == null) continue;
                    int localCount = 0;
                    string updated = OfficeTextSearch.Replace(
                        paragraphTexts[index],
                        oldText,
                        newText,
                        stringComparison,
                        wholeWords,
                        ref localCount);
                    if (localCount == 0) continue;

                    count += localCount;
                    if (replace) paragraph.Text = updated;
                    foundParagraphs.Add(paragraph);
                }
                return foundParagraphs;
            }

            var segments = SearchText(paragraphTexts, oldText, stringComparison);
            segments.RemoveAll(segment => !IsSegmentValid(paragraphs, segment));
            count += segments.Count;
            if (segments.Count == 0) return foundParagraphs;

            if (!replace) {
                foreach (WordTextSegment segment in segments) {
                    WordParagraph paragraph = paragraphs[segment.BeginIndex];
                    if (!foundParagraphs.Any(found => found.ParagraphNode == paragraph.ParagraphNode)) {
                        foundParagraphs.Add(paragraph);
                    }
                }
                return foundParagraphs;
            }

            var updatedTexts = new string?[paragraphTexts.Length];
            var removeParas = new List<int>();
            // Later edits leave the original offsets of earlier matches intact.
            for (int index = segments.Count - 1; index >= 0; index--) {
                WordTextSegment segment = segments[index];
                int begin = segment.BeginIndex;
                int end = segment.EndIndex;
                string beginText = updatedTexts[begin] ?? paragraphTexts[begin];

                if (begin == end) {
                    int matchLength = segment.EndChar - segment.BeginChar + 1;
                    updatedTexts[begin] = beginText.Remove(segment.BeginChar, matchLength).Insert(segment.BeginChar, newText);
                    continue;
                }

                string endText = updatedTexts[end] ?? paragraphTexts[end];
                updatedTexts[begin] = beginText.Substring(0, segment.BeginChar) + newText;
                updatedTexts[end] = endText.Substring(segment.EndChar + 1);
                for (int interior = end - 1; interior > begin; interior--) {
                    removeParas.Add(interior);
                }
            }

            for (int index = 0; index < updatedTexts.Length; index++) {
                if (updatedTexts[index] is { } updated) {
                    paragraphs[index].Text = updated;
                }
            }
            foreach (int index in removeParas) {
                paragraphs[index].Remove();
            }
            return foundParagraphs;
        }

        private static bool HasCrossParagraphMatch(
            IReadOnlyList<string> paragraphTexts,
            string searched,
            StringComparison stringComparison) {
            if (searched.Length < 2 || paragraphTexts.Count < 2) return false;
            if (stringComparison == StringComparison.Ordinal) {
                return HasCrossParagraphOrdinalMatch(paragraphTexts, searched);
            }

            int tailLength = searched.Length - 1;
            string tail = paragraphTexts[0].Length <= tailLength
                ? paragraphTexts[0]
                : paragraphTexts[0].Substring(paragraphTexts[0].Length - tailLength);
            for (int index = 1; index < paragraphTexts.Count; index++) {
                string current = paragraphTexts[index];
                int prefixLength = Math.Min(tailLength, current.Length);
                string boundary = tail + current.Substring(0, prefixLength);
                int searchIndex = 0;
                while (searchIndex < tail.Length) {
                    int matchIndex = boundary.IndexOf(searched, searchIndex, stringComparison);
                    if (matchIndex < 0 || matchIndex >= tail.Length) break;
                    if (matchIndex + searched.Length > tail.Length) return true;
                    searchIndex = matchIndex + 1;
                }

                string combined = tail + current;
                tail = combined.Length <= tailLength
                    ? combined
                    : combined.Substring(combined.Length - tailLength);
            }
            return false;
        }

        private static bool HasCrossParagraphOrdinalMatch(
            IReadOnlyList<string> paragraphTexts,
            string searched) {
            int maximumTailLength = searched.Length - 1;
            var tail = new char[maximumTailLength];
            int tailCount = 0;
            for (int index = 0; index < paragraphTexts.Count; index++) {
                string current = paragraphTexts[index];
                if (index > 0 && ContainsOrdinalMatchAcrossBoundary(tail, tailCount, current, searched)) {
                    return true;
                }

                if (current.Length >= maximumTailLength) {
                    current.CopyTo(current.Length - maximumTailLength, tail, 0, maximumTailLength);
                    tailCount = maximumTailLength;
                    continue;
                }

                int retained = Math.Min(tailCount, maximumTailLength - current.Length);
                if (retained > 0) Array.Copy(tail, tailCount - retained, tail, 0, retained);
                current.CopyTo(0, tail, retained, current.Length);
                tailCount = retained + current.Length;
            }
            return false;
        }

        private static bool ContainsOrdinalMatchAcrossBoundary(
            char[] tail,
            int tailCount,
            string current,
            string searched) {
            int combinedLength = tailCount + current.Length;
            int firstStart = Math.Max(0, tailCount - searched.Length + 1);
            for (int start = firstStart; start < tailCount && start + searched.Length <= combinedLength; start++) {
                int matchIndex = 0;
                while (matchIndex < searched.Length) {
                    int combinedIndex = start + matchIndex;
                    char value = combinedIndex < tailCount
                        ? tail[combinedIndex]
                        : current[combinedIndex - tailCount];
                    if (value != searched[matchIndex]) break;
                    matchIndex++;
                }
                if (matchIndex == searched.Length) return true;
            }
            return false;
        }

        private static List<WordTextSegment> SearchText(string[] paragraphTexts, string searched, StringComparison stringComparison) {
            var segments = new List<WordTextSegment>();
            string text = string.Concat(paragraphTexts);
            int lastStart = text.Length - searched.Length;
            int paragraphIndex = 0;
            int paragraphStart = 0;
            bool ordinal = stringComparison is StringComparison.Ordinal or StringComparison.OrdinalIgnoreCase;
            int searchFrom = 0;
            while (searchFrom <= lastStart) {
                int matchStart = ordinal
                    ? text.IndexOf(searched, searchFrom, stringComparison)
                    : FindFixedWidthMatch(searchFrom);
                if (matchStart < 0) break;

                int matchEnd = matchStart + searched.Length - 1;
                int beginChar = ResolveParagraphOffset(matchStart);
                int beginIndex = paragraphIndex;
                int endChar = ResolveParagraphOffset(matchEnd);
                segments.Add(new WordTextSegment {
                    BeginIndex = beginIndex,
                    BeginChar = beginChar,
                    EndIndex = paragraphIndex,
                    EndChar = endChar
                });
                searchFrom = matchEnd + 1;
            }
            return segments;

            int FindFixedWidthMatch(int start) {
                // Culture-sensitive IndexOf can match a different number of UTF-16 code units.
                // The existing HTML replacement contract compares one code unit at a time.
                for (; start <= lastStart; start++) {
                    int matched = 0;
                    while (matched < searched.Length &&
                        string.Compare(text, start + matched, searched, matched, 1, stringComparison) == 0) {
                        matched++;
                    }
                    if (matched == searched.Length) return start;
                }
                return -1;
            }

            int ResolveParagraphOffset(int offset) {
                while (offset - paragraphStart >= paragraphTexts[paragraphIndex].Length) {
                    paragraphStart += paragraphTexts[paragraphIndex].Length;
                    paragraphIndex++;
                }
                return offset - paragraphStart;
            }
        }

        private delegate void SearchScopeVisitor(IReadOnlyList<WordParagraph> paragraphs, List<WordParagraph>? destination);

        private void ForEachSearchScope(SearchScopeVisitor visit, WordSearchResult? result, WordSection? section = null) {
            visit(section?.Paragraphs ?? this.Paragraphs, result?.MutableBodyParagraphs);
            WordPartView? main = WordPackageView.For(this).Main;
            OfficeXmlNode body = main?.RootNamed(WordXml.W, "document").WChild("body") ?? default;
            if (!body.WChild("tbl").IsNone)
                VisitTables(section == null ? body.ModelChildren("tbl") : WordInlineCollections.SectionBlocks(section, this)
                    .Where(node => node.Is(WordXml.W, "tbl") && node.IsModelElement()), result?.MutableTableParagraphs);

            // A document-level operation edits each authored running story once, even when several
            // section references point to the same part. Section searches retain their resolved roles.
            HashSet<string>? visitedStories = section == null ? new HashSet<string>(StringComparer.OrdinalIgnoreCase) : null;
            if (section != null) {
                VisitSectionStories(section, resolveLinks: true);
                return;
            }

            foreach (WordSection current in Sections) {
                VisitSectionStories(current, resolveLinks: false);
            }

            VisitNotes(WordPackageView.FootnotesRelationshipType, "footnote", result?.MutableFootnoteParagraphs);
            VisitNotes(WordPackageView.EndnotesRelationshipType, "endnote", result?.MutableEndnoteParagraphs);

            void VisitSectionStories(WordSection current, bool resolveLinks) {
                var headers = current.Headers;
                var footers = current.Footers;
                VisitHeaderFooter(resolveLinks ? current.ResolveDefaultHeader() : headers.Default, result?.MutableDefaultHeaderParagraphs);
                VisitHeaderFooter(resolveLinks ? current.ResolveEvenHeader() : headers.Even, result?.MutableEvenPageHeaderParagraphs);
                VisitHeaderFooter(resolveLinks ? current.ResolveFirstHeader() : headers.First, result?.MutableFirstPageHeaderParagraphs);
                VisitHeaderFooter(resolveLinks ? current.ResolveDefaultFooter() : footers.Default, result?.MutableDefaultFooterParagraphs);
                VisitHeaderFooter(resolveLinks ? current.ResolveEvenFooter() : footers.Even, result?.MutableEvenPageFooterParagraphs);
                VisitHeaderFooter(resolveLinks ? current.ResolveFirstFooter() : footers.First, result?.MutableFirstPageFooterParagraphs);
            }

            void VisitHeaderFooter(WordHeaderFooter? part, List<WordParagraph>? destination) {
                if (part == null) return;
                OfficeXmlNode story = part.StoryRoot;
                if (story.IsNone) return;
                if (visitedStories != null && part.StoryPartName is { } name &&
                    !visitedStories.Add(OfficeOpcPackage.GetPartIdentity(name))) return;
                visit(part.Paragraphs, destination);
                VisitTables(part.StoryRoot.ModelChildren("tbl"), destination);
            }

            void VisitNotes(string relationshipType, string noteName, List<WordParagraph>? destination) {
                WordPartView? part = WordPackageView.For(this).Main?.FirstPart(relationshipType);
                if (part == null) return;
                OfficeXmlNode root = part.Root;
                if (root.Tree is { } tree) RegisterRunningStory(part.PartName, tree);
                foreach (OfficeXmlNode retained in root.ModelChildren(noteName).Where(WordNoteResolver.IsOrdinary).Select(TrackRetainedNode).ToArray()) {
                    // Separate notes are separate stories, even when matching may span paragraphs.
                    OfficeXmlNode note = ReadRetainedNode(retained);
                    visit(note.ModelChildren("p").SelectMany(paragraph => this.ConvertParagraphNodeToWordParagraphs(paragraph)).ToList(), destination);
                    VisitTables(ReadRetainedNode(retained).ModelChildren("tbl"), destination);
                }
            }

            // Each table is its own scope, followed by the tables nested in its cells, in document order.
            void VisitTables(IEnumerable<OfficeXmlNode> tables, List<WordParagraph>? destination) {
                var pending = new Stack<WordTable>(tables.Reverse().Select(table => new WordTable(this, table, readOnly: true)));
                while (pending.Count > 0) {
                    WordTable table = pending.Pop();
                    visit(table.Paragraphs, destination);
                    var nested = new List<OfficeXmlNode>();
                    foreach (OfficeXmlNode row in WordTableXml.Rows(table.TableNode)) {
                        if (!row.IsModelElement()) continue;
                        foreach (OfficeXmlNode cell in WordTableXml.Cells(row)) {
                            if (cell.IsModelElement()) CollectCellTables(cell, nested);
                        }
                    }
                    for (int index = nested.Count - 1; index >= 0; index--) pending.Push(new WordTable(this, nested[index], readOnly: true));
                }
            }

            // Content controls and custom XML can wrap a nested table. Stop at each table so its own nested tables are visited once.
            static void CollectCellTables(OfficeXmlNode container, List<OfficeXmlNode> tables) {
                foreach (OfficeXmlNode child in container.Children()) {
                    if (child.NamespaceId != WordXml.W || !child.IsModelElement()) continue;
                    if (child.LocalName == "tbl") {
                        tables.Add(child);
                    } else if (child.LocalName is "sdt" or "sdtContent" or "customXml") {
                        CollectCellTables(child, tables);
                    }
                }
            }
        }

        private static bool IsSegmentValid(IReadOnlyList<WordParagraph> paragraphs, WordTextSegment ts) {
            if (paragraphs is null || ts is null) {
                return false;
            }

            if (ts.BeginIndex < 0 || ts.EndIndex < ts.BeginIndex || ts.EndIndex >= paragraphs.Count) {
                return false;
            }

            var beginPara = paragraphs[ts.BeginIndex];
            var endPara = paragraphs[ts.EndIndex];

            if (beginPara is null || endPara is null) {
                return false;
            }

            if (ts.BeginChar < 0 || ts.BeginChar >= beginPara.Text.Length) {
                return false;
            }

            if (ts.EndChar < 0 || ts.EndChar >= endPara.Text.Length) {
                return false;
            }

            return true;
        }
    }
}
