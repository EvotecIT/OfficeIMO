using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    /// <summary>
    /// Where bookmarks, headings, sections, page breaks and list numbers are, each read in one walk on first use. A
    /// field update writes result text only, so these stay valid until it finishes.
    /// </summary>
    private sealed class FieldPositions {
        private const int W = FieldNamespace;
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _body;
        private Dictionary<string, OfficeXmlNode>? _bookmarks;
        private Dictionary<OfficeXmlNode, int>? _pages;
        private int _pageCount;
        private Dictionary<OfficeXmlNode, int>? _paragraphOrder;
        private readonly List<(int Order, OfficeXmlNode Paragraph)>?[] _headings = new List<(int, OfficeXmlNode)>?[10];
        private Dictionary<OfficeXmlNode, int>? _sections;
        private readonly List<int> _sectionPages = new();
        private Dictionary<OfficeXmlNode, ReferenceListNumber>? _listNumbers;

        internal FieldPositions(WordDocument document) {
            _document = document;
            _body = WordFieldInventory.BodyNode(document);
        }

        /// <summary>The first bookmark with this name in the body, headers, footers and notes.</summary>
        internal OfficeXmlNode FindBookmark(string name) {
            if (_bookmarks == null) {
                _bookmarks = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
                foreach (WordFieldInventory.NodeFieldRoot story in WordFieldInventory.EnumerateStories(_document)) {
                    foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(story.Root)) {
                        if (node.Is(W, "bookmarkStart") && node.Attribute(W, "name") is { } key && !_bookmarks.ContainsKey(key))
                            _bookmarks.Add(key, node);
                    }
                }
            }
            return _bookmarks.TryGetValue(name, out OfficeXmlNode start) ? start : default;
        }

        /// <summary>The number of pages the explicit page and section breaks of the body give.</summary>
        internal int PageCount {
            get {
                ReadPages();
                return _pageCount;
            }
        }

        /// <summary>The page <paramref name="anchor"/> is on by explicit breaks, or null when it is not in a body paragraph.</summary>
        internal int? FindPage(OfficeXmlNode anchor) {
            OfficeXmlNode paragraph = anchor.AncestorOrSelf(W, "p");
            if (paragraph.IsNone) return null;
            return ReadPages().TryGetValue(paragraph, out int page) ? page + CountParagraphPageBreaks(paragraph, anchor) : null;
        }

        private Dictionary<OfficeXmlNode, int> ReadPages() {
            if (_pages != null) return _pages;
            _pages = new Dictionary<OfficeXmlNode, int>();
            var sectionStarts = new WordSectionPageStarts(_body);
            int page = 1;
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(_body)) {
                if (!node.Is(W, "p")) continue;
                _pages[node] = page;
                page += CountParagraphPageBreaks(node);
                if (sectionStarts.StartsNewPageAfter(node)) page++;
            }
            _pageCount = page;
            return _pages;
        }

        /// <summary>The nearest heading of this level before the body paragraph that holds <paramref name="anchor"/>.</summary>
        internal OfficeXmlNode FindPrecedingHeading(OfficeXmlNode anchor, int level) {
            if (_paragraphOrder == null) {
                _paragraphOrder = new Dictionary<OfficeXmlNode, int>();
                foreach (OfficeXmlNode paragraph in WordFieldInventory.EnumerateFieldContent(_body)) {
                    if (!paragraph.Is(W, "p")) continue;
                    int order = _paragraphOrder.Count;
                    _paragraphOrder[paragraph] = order;
                    int paragraphLevel = _document.GetHeadingLevel(paragraph.Child(W, "pPr").Child(W, "pStyle").Attribute(W, "val"));
                    if (paragraphLevel > 0 && paragraphLevel < _headings.Length) (_headings[paragraphLevel] ??= new()).Add((order, paragraph));
                }
            }

            OfficeXmlNode target = anchor.AncestorOrSelf(W, "p");
            if (target.IsNone || !_paragraphOrder.TryGetValue(target, out int position) ||
                level <= 0 || level >= _headings.Length || _headings[level] is not { } headings) return default;
            int low = 0;
            int high = headings.Count;
            while (low < high) {
                int middle = (low + high) / 2;
                if (headings[middle].Order < position) low = middle + 1;
                else high = middle;
            }
            return low == 0 ? default : headings[low - 1].Paragraph;
        }

        /// <summary>The number and page count of the body section that holds <paramref name="anchor"/>.</summary>
        internal bool TryFindSection(OfficeXmlNode anchor, out int number, out int pages) {
            if (_sections == null) {
                _sections = new Dictionary<OfficeXmlNode, int>();
                bool startsSection = true;
                foreach (OfficeXmlNode child in _body.Children()) {
                    if (child.Is(W, "sectPr")) continue;
                    if (startsSection) _sectionPages.Add(1);
                    _sectionPages[_sectionPages.Count - 1] += CountExplicitPageAdvances(child);
                    _sections[child] = _sectionPages.Count;
                    startsSection = HasSectionBoundary(child);
                }
            }

            OfficeXmlNode block = anchor;
            while (block.Exists && block.Parent != _body) block = block.Parent;
            bool found = _sections.TryGetValue(block, out number);
            pages = found ? _sectionPages[number - 1] : 0;
            return found;
        }

        /// <summary>The list number of a body paragraph, or why it has none.</summary>
        internal bool TryFindListNumber(
            OfficeXmlNode paragraph,
            IReadOnlyDictionary<int, ReferenceNumberingDefinition> definitions,
            IReadOnlyDictionary<string, ReferenceParagraphNumbering> styleNumbering,
            out ReferenceListNumber? number,
            out string? diagnostic) {
            _listNumbers ??= ReadListNumbers(_body, definitions, styleNumbering);
            diagnostic = null;
            if (_listNumbers.TryGetValue(paragraph, out number)) return true;

            if (paragraph.IsNone || !paragraph.IsInside(_body)) {
                diagnostic = "REF paragraph-number switch could not match the bookmarked paragraph in document order.";
            } else if (!TryGetParagraphNumbering(paragraph, styleNumbering, out int numberId, out int level)) {
                diagnostic = "REF paragraph-number switch needs a bookmark in a directly or style-numbered paragraph.";
            } else if (!definitions.TryGetValue(numberId, out ReferenceNumberingDefinition definition) ||
                !definition.Levels.TryGetValue(level, out ReferenceLevelDefinition levelDefinition)) {
                diagnostic = "REF paragraph-number switch could not resolve the numbering definition for the bookmarked paragraph.";
            } else if (!IsSupportedReferenceNumberFormat(levelDefinition.NumberFormat)) {
                diagnostic = $"REF paragraph-number switch does not support numbering format {levelDefinition.NumberFormat ?? "unknown"}.";
            } else {
                diagnostic = "REF paragraph-number switch could not match the bookmarked paragraph in document order.";
            }
            return false;
        }

        private static Dictionary<OfficeXmlNode, ReferenceListNumber> ReadListNumbers(
            OfficeXmlNode body,
            IReadOnlyDictionary<int, ReferenceNumberingDefinition> definitions,
            IReadOnlyDictionary<string, ReferenceParagraphNumbering> styleNumbering) {
            var numbers = new Dictionary<OfficeXmlNode, ReferenceListNumber>();
            var latest = new Dictionary<int, ReferenceListNumber>();
            foreach (OfficeXmlNode paragraph in WordFieldInventory.EnumerateFieldContent(body)) {
                if (!paragraph.Is(W, "p") ||
                    !TryGetParagraphNumbering(paragraph, styleNumbering, out int numberId, out int level) ||
                    !definitions.TryGetValue(numberId, out ReferenceNumberingDefinition definition) ||
                    !definition.Levels.TryGetValue(level, out ReferenceLevelDefinition levelDefinition) ||
                    !IsSupportedReferenceNumberFormat(levelDefinition.NumberFormat)) continue;

                // An item ends the numbering of the levels below it.
                latest.TryGetValue(numberId, out ReferenceListNumber? outer);
                while (outer != null && outer.Level > level) outer = outer.Outer;
                int value = levelDefinition.Start;
                if (outer != null && outer.Level == level) {
                    value = outer.Value + 1;
                    outer = outer.Outer;
                }
                var number = new ReferenceListNumber(numberId, level, value, levelDefinition.NumberFormat, levelDefinition.LevelText, outer);
                latest[numberId] = number;
                numbers[paragraph] = number;
            }
            return numbers;
        }
    }

    /// <summary>One item's list number, with the items of the outer levels it continues.</summary>
    private sealed class ReferenceListNumber {
        internal ReferenceListNumber(int numberId, int level, int value, string? format, string? levelText, ReferenceListNumber? outer) {
            NumberId = numberId;
            Level = level;
            Value = value;
            Format = format;
            LevelText = levelText;
            Outer = outer;
        }

        internal int NumberId { get; }
        internal int Level { get; }
        internal int Value { get; }
        internal string? Format { get; }
        internal string? LevelText { get; }
        internal ReferenceListNumber? Outer { get; }

        internal string FormattedValue => FormatReferenceNumber(Value, Format);

        /// <summary>The item this number takes the given level from, or null when that level was not numbered.</summary>
        internal ReferenceListNumber? AtLevel(int level) {
            ReferenceListNumber? number = this;
            while (number != null && number.Level > level) number = number.Outer;
            return number?.Level == level ? number : null;
        }
    }
}
