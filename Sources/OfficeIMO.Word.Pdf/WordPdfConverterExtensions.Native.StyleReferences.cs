using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static readonly AsyncLocal<NativeStyleReferences?> NativeStyleReferenceScope = new();

    private static NativeStyleReferences? CurrentNativeStyleReferences => NativeStyleReferenceScope.Value;

    private static IDisposable UseNativeStyleReferences(NativeStyleReferences? references) => new NativeStyleReferenceRestore(references);

    private sealed class NativeStyleReferenceRestore : IDisposable {
        private readonly NativeStyleReferences? _previous = NativeStyleReferenceScope.Value;

        internal NativeStyleReferenceRestore(NativeStyleReferences? references) => NativeStyleReferenceScope.Value = references;

        public void Dispose() => NativeStyleReferenceScope.Value = _previous;
    }

    /// <summary>
    /// The body text that the STYLEREF fields of headers and footers can show, and the bookmarks whose page the PAGEREF fields of the
    /// body show. Their first run marks the page they are laid out on.
    /// </summary>
    private sealed class NativeStyleReferences {
        private static readonly Regex FieldCode = new("^\\s*STYLEREF\\s+(?:\"(?<name>[^\"]*)\"|(?<name>[^\\s\"\\\\]+))(?<rest>.*)$",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

        // By the run of the field's result.
        private readonly Dictionary<OfficeXmlNode, PdfCore.PdfPageNumberText> _pageNumbers = new();

        // The styled texts of the body in document order, and an empty one for each bookmark.
        private readonly List<(string Style, IReadOnlyList<TextPart> Text)> _texts = new();
        private readonly Dictionary<OfficeXmlNode, string> _marks = new();
        // By the name a field gives; null for a style the document does not have.
        private readonly Dictionary<string, string?> _styles = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>A piece of text, or a page number that the layout keeps current.</summary>
        private readonly record struct TextPart(string Text, PdfCore.PdfPageNumberText? PageNumber) {
            public override string ToString() => PageNumber?.PlainText ?? Text;
        }

        /// <summary>Reads the text the document's running fields refer to, or returns null when there are no such fields.</summary>
        internal static NativeStyleReferences? Read(WordDocument document, IReadOnlyList<NativePageReference> pageReferences, CancellationToken cancellationToken) {
            var references = new NativeStyleReferences();
            foreach (OfficeXmlNode story in document.HeaderFooterRootNodes()) {
                foreach (NativeField field in ReadNativeFields(story, cancellationToken))
                    if (FieldCode.Match(field.Code.ToString()) is { Success: true } match && !references._styles.ContainsKey(match.Groups["name"].Value))
                        references._styles.Add(match.Groups["name"].Value, FindStyle(document, match.Groups["name"].Value));
            }
            foreach (NativePageReference field in pageReferences)
                references._pageNumbers[field.Result.Parent] = new PdfCore.PdfPageNumberText(
                    references.GetBookmarkMark(document, field.Bookmark), MapNativePageNumberFieldStyle(field.Code), WordXml.VisibleText(field.Result));
            var targets = new HashSet<string>(references._styles.Values.OfType<string>(), StringComparer.Ordinal);
            if (targets.Count == 0) return references._texts.Count > 0 ? references : null;
            string? defaultStyle = document.StylesNode().WElements("style")
                .FirstOrDefault(style => style.WAttr("type") == "paragraph" && WordXml.ParseBoolean(style.WAttr("default")) == true).WAttr("styleId");
            foreach (OfficeXmlNode paragraph in document.BodyNode().DescendantElements().Where(node => node.IsW("p"))) {
                cancellationToken.ThrowIfCancellationRequested();
                references.ReadParagraph(document, paragraph, targets, defaultStyle);
            }
            return references._texts.Count > 0 ? references : null;
        }

        internal IReadOnlyList<PdfCore.PdfPageNumberText> PageNumbers => _pageNumbers.Values.ToArray();

        /// <summary>Shows the page of a PAGEREF field's bookmark in place of the number its result stores.</summary>
        internal PdfCore.PdfTextRun ShowPageNumber(PdfCore.PdfTextRun run, OfficeXmlNode node, bool capitals) {
            if (!_pageNumbers.TryGetValue(node, out PdfCore.PdfPageNumberText? number)) return run;
            number.InCapitals = capitals;
            return run.Text == number.Text ? run.WithPageNumber(number) : run;
        }

        private readonly Dictionary<OfficeXmlNode, int> _bookmarkMarks = new();

        // The page of a bookmark is that of the text after it, at the end of a paragraph that of the text before it. Where a page or
        // column break ends the paragraph, the text after it is that of the next one.
        private int GetBookmarkMark(WordDocument document, OfficeXmlNode bookmark) {
            if (_bookmarkMarks.TryGetValue(bookmark, out int mark)) return mark;
            OfficeXmlNode paragraph = bookmark.Ancestor(WordXml.W, "p");
            bool passed = paragraph.IsNone, atEnd = false, broken = false;
            if (passed) paragraph = FindNextParagraph(bookmark);
            OfficeXmlNode target = paragraph;
            if (paragraph.Exists) ReadParagraphContent();
            if (broken && FindNextParagraph(paragraph) is { Exists: true } next) {
                (target, paragraph, passed, atEnd) = (next, next, true, false);
                ReadParagraphContent();
            }
            mark = _texts.Count;
            if (target.Exists) Add(string.Empty, Array.Empty<TextPart>(), target, atEnd);
            else _texts.Add((string.Empty, Array.Empty<TextPart>()));
            _bookmarkMarks.Add(bookmark, mark);
            return mark;

            void ReadParagraphContent() {
                var drawn = new HashSet<OfficeXmlNode>(ReadRuns(document, paragraph).Select(run => run.Run));
                foreach (OfficeXmlNode node in paragraph.DescendantElements()) {
                    passed |= node == bookmark;
                    if (IsNativeFlowBreak(node)) {
                        broken |= drawn.Contains(node.Parent) && !node.ElementsAfter().Any(IsShownContent);
                    } else if (drawn.Contains(node) && node.Elements().Any(IsShownContent)) {
                        (target, atEnd, broken) = (node, !passed, false);
                        if (passed) return;
                    }
                }
            }
        }

        private static bool IsShownContent(OfficeXmlNode child) => !child.IsW("rPr") && !child.IsW("lastRenderedPageBreak") && !IsNativeFlowBreak(child);

        private static OfficeXmlNode FindNextParagraph(OfficeXmlNode node) {
            for (OfficeXmlNode block = node; block.Exists && !block.IsW("body"); block = block.Parent) {
                for (OfficeXmlNode next = block.NextSibling; next.Exists; next = next.NextSibling)
                    if ((next.IsW("p") ? next : next.DescendantElements().FirstOrDefault(inner => inner.IsW("p"))) is { Exists: true } paragraph) return paragraph;
            }
            return default;
        }

        // A number stands for the heading of that level. Other names are those of the style or its aliases, not its identifier.
        private static string? FindStyle(WordDocument document, string name) {
            string[] names = name.Split(',').Select(part => part.Trim()).Where(part => part.Length > 0).ToArray();
            if (names.Length == 1 && names[0].Length == 1 && names[0][0] is >= '1' and <= '9') names[0] = "heading " + names[0];
            foreach (OfficeXmlNode style in document.StylesNode().WElements("style")) {
                if (style.WAttr("type") is not ("paragraph" or "character")) continue;
                IEnumerable<string> own = new[] { style.WChild("name").WAttr("val") ?? string.Empty }
                    .Concat((style.WChild("aliases").WAttr("val") ?? string.Empty).Split(',').Select(alias => alias.Trim()));
                if (own.Any(candidate => names.Contains(candidate, StringComparer.OrdinalIgnoreCase))) return style.WAttr("styleId");
            }
            return null;
        }

        private void ReadParagraph(WordDocument document, OfficeXmlNode paragraph, HashSet<string> targets, string? defaultStyle) {
            string? style = paragraph.WChild("pPr").WChild("pStyle").WAttr("val") ?? defaultStyle;
            bool wanted = style != null && targets.Contains(style);
            if (!wanted && !paragraph.DescendantElements().Any(node => node.IsW("rStyle") && node.WAttr("val") is { } own && targets.Contains(own))) return;
            var whole = new List<TextPart>();
            OfficeXmlNode first = default;
            // Neighbouring runs of one character style are one text, whatever else formats them.
            string? stretchStyle = null;
            OfficeXmlNode stretchStart = default;
            var stretch = new List<TextPart>();
            foreach ((OfficeXmlNode run, string text) in ReadRuns(document, paragraph)) {
                if (first.IsNone) first = run;
                var part = new TextPart(text, _pageNumbers.TryGetValue(run, out PdfCore.PdfPageNumberText? number) ? number : null);
                whole.Add(part);
                string? own = run.WChild("rPr").WChild("rStyle").WAttr("val");
                if (own != stretchStyle) {
                    EndStretch();
                    stretchStyle = own;
                    stretchStart = run;
                }
                stretch.Add(part);
            }
            EndStretch();
            if (wanted) Add(style!, whole, first.Exists ? first : paragraph);

            void EndStretch() {
                if (stretchStyle != null && targets.Contains(stretchStyle) && stretch.Any(part => part.Text.Length > 0)) Add(stretchStyle, stretch, stretchStart);
                stretch = new List<TextPart>();
            }
        }

        // The runs that the body draws text of. Their text is that of the page, without field codes and what a tracked change removed.
        // Word leaves the state of a check box or drop-down field out of a STYLEREF result.
        private static List<(OfficeXmlNode Run, string Text)> ReadRuns(WordDocument document, OfficeXmlNode paragraph) {
            WordParagraph view = document.ParagraphView(paragraph);
            var sources = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            var runs = new List<(OfficeXmlNode Run, string Text)>();
            foreach (WordParagraph run in GetNativeRuns(view, includeInlineContentControls: true, sources)) {
                bool isState = IsNativeFormFieldState(run);
                string text = isState ? string.Empty : ReadText(run.EffectiveRunContentNodes());
                if (text.Length == 0 && !isState || IsNativeHiddenTextRun(run, view)) continue;
                runs.Add((sources.TryGetValue(run.RunNode(), out OfficeXmlNode source) ? source : run.RunNode(), text));
            }
            return runs;
        }

        private static string ReadText(IEnumerable<OfficeXmlNode> content) => string.Concat(content.Select(child =>
            child.IsW("t") ? WordXml.VisibleText(child) : child.IsW("tab") ? "\t" : child.IsW("noBreakHyphen") ? "\u2011" : child.IsW("br") || child.IsW("cr") ? " " : string.Empty));

        // The mark stands at the first word of the run, or at its last one.
        private void Add(string style, IReadOnlyList<TextPart> text, OfficeXmlNode run, bool atEnd = false) {
            string mark = PdfCore.PdfTextRun.PageMarkPrefix + _texts.Count.ToString(CultureInfo.InvariantCulture) +
                (atEnd ? NativeReviewMarkup.BalloonEndSuffix : NativeReviewMarkup.BalloonStartSuffix);
            _marks[run] = _marks.TryGetValue(run, out string? existing) ? existing + "," + mark : mark;
            _texts.Add((style, text));
        }

        /// <summary>Adds the marks of a run, or of a paragraph without text, to the anchor it has.</summary>
        internal string? AddMarks(string? anchor, OfficeXmlNode node) => !_marks.TryGetValue(node, out string? marks) ? anchor
            : anchor == null ? NativeReviewMarkup.CommentAnchorPrefix + marks
            : anchor + (anchor.IndexOf(NativeReviewMarkup.CommentAnchorPrefix, StringComparison.Ordinal) >= 0 ? "," : ";" + NativeReviewMarkup.CommentAnchorPrefix) + marks;

        /// <summary>
        /// The result of a field on a page: the first text of its style there, or with <c>\l</c> the last one. A page without any
        /// shows the nearest text before it, and otherwise the nearest after it. Null when the field keeps its stored result.
        /// </summary>
        internal string? Resolve(string code, PdfCore.PdfRunningContentContext context) {
            if (FieldCode.Match(code) is not { Success: true } match || !_styles.TryGetValue(match.Groups["name"].Value, out string? style) || style == null ||
                context.PageMarks is not { } pages) return null;
            bool last = false;
            Func<string, string> format = text => text;
            foreach (string part in Regex.Split(match.Groups["rest"].Value.Trim(), "\\s*(?=\\\\)").Where(part => part.Length > 0)) {
                switch (Regex.Replace(part.Trim(), "\\s+", " ").ToUpperInvariant()) {
                    case "\\L": last = true; break;
                    case "\\* MERGEFORMAT" or "\\* CHARFORMAT": break;
                    case "\\* UPPER": format = text => text.ToUpper(CultureInfo.CurrentCulture); break;
                    case "\\* LOWER": format = text => text.ToLower(CultureInfo.CurrentCulture); break;
                    // Paragraph numbers and positions.
                    default: return null;
                }
            }
            if (!IndexPages(pages).TryGetValue(style, out List<StyledPage>? styled)) return null;
            int page = context.DocumentPageNumber - 1, position = 0;
            // The first page with the style that is not before this one.
            for (int end = styled.Count; position < end;) {
                int middle = (position + end) / 2;
                if (styled[middle].Page < page) position = middle + 1;
                else end = middle;
            }
            int found = position < styled.Count && styled[position].Page == page ? last ? styled[position].Last : styled[position].First
                : position > 0 ? styled[position - 1].Last : styled[position].First;
            return format(string.Concat(_texts[found].Text));
        }

        /// <summary>The first and the last text of a style on a page.</summary>
        private readonly record struct StyledPage(int Page, int First, int Last);

        private IReadOnlyList<IReadOnlyList<int>>? _indexedPages;
        private readonly Dictionary<string, List<StyledPage>> _pagesByStyle = new(StringComparer.Ordinal);

        /// <summary>The pages that hold text of each style, in order. The pages of one layout pass are read once for all its fields.</summary>
        private Dictionary<string, List<StyledPage>> IndexPages(IReadOnlyList<IReadOnlyList<int>> pages) {
            if (ReferenceEquals(pages, _indexedPages)) return _pagesByStyle;
            _pagesByStyle.Clear();
            for (int page = 0; page < pages.Count; page++) {
                foreach (int mark in pages[page]) {
                    if (mark >= _texts.Count) continue;
                    string style = _texts[mark].Style;
                    if (!_pagesByStyle.TryGetValue(style, out List<StyledPage>? styled)) _pagesByStyle.Add(style, styled = new List<StyledPage>());
                    if (styled.Count > 0 && styled[styled.Count - 1] is var known && known.Page == page) styled[styled.Count - 1] = known with { Last = mark };
                    else styled.Add(new StyledPage(page, mark, mark));
                }
            }
            _indexedPages = pages;
            return _pagesByStyle;
        }
    }

    /// <summary>The anchor of a paragraph's mark, which stands for a paragraph without text.</summary>
    private static string? GetNativeMarkAnchor(OfficeXmlNode paragraph) {
        // Of a paragraph that is drawn in parts, the last one ends with the mark. The page of its start is that of the first one.
        (paragraph, bool holdsStart, bool holdsMark) = GetNativeNodeSource(paragraph);
        string? anchor = holdsMark ? CurrentNativeReviewMarkup?.GetMarkAnchor(paragraph) : null;
        return holdsStart && CurrentNativeStyleReferences is { } references ? references.AddMarks(anchor, paragraph) : anchor;
    }
}
