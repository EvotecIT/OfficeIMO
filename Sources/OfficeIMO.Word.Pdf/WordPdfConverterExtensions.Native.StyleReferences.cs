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
    /// body show, and the headings and link targets of the PDF. Their runs, and the page and column breaks in them, mark the pages they are laid out on.
    /// </summary>
    private sealed partial class NativeStyleReferences {
        private static readonly Regex FieldCode = new("^\\s*STYLEREF\\s+(?:\"(?<name>[^\"]*)\"|(?<name>[^\\s\"\\\\]+))(?<rest>.*)$",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

        // By the run of the field's result.
        private readonly Dictionary<OfficeXmlNode, PdfCore.PdfPageNumberText> _pageNumbers = new();

        // The styled texts of the body in document order, and an empty one for each bookmark. The rest of a text of a character style
        // after a break is a text too; it belongs to the whole one.
        private readonly List<(string Style, IReadOnlyList<TextPart> Text, int Whole)> _texts = new();
        private readonly Dictionary<OfficeXmlNode, string> _marks = new();
        private (OfficeXmlNode Paragraph, List<RunPiece> Pieces) _bookmarked = (default, new List<RunPiece>());
        // By the run and the number of the break in it.
        private readonly Dictionary<(OfficeXmlNode Run, int Break), (string? Before, string? After)> _breakMarks = new();
        // By the name a field gives; null for a style the document does not have.
        private readonly Dictionary<string, string?> _styles = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>A piece of text, or a page number that the layout keeps current.</summary>
        // Word cuts the result of a field there.
        private const int LongestResult = 256;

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
                    2 * references.GetBookmarkMark(document, field.Bookmark, cancellationToken), MapNativePageNumberFieldStyle(field.Code), WordXml.VisibleText(field.Result));
            references.ReadNavigation(document, cancellationToken);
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

        /// <summary>Text of a run, or one of its page and column breaks.</summary>
        private readonly record struct RunPiece(OfficeXmlNode Run, string Text, int Break = -1, bool EndsPage = false, string? FieldState = null) {
            internal bool IsBreak => Break >= 0;
        }

        // The page of a bookmark is that of the character after it. A page break stands on the page it ends, and the mark of a paragraph
        // on the page of the text or break before it. Where the bookmark goes on to text, it leaves out the page breaks and paragraph
        // marks that it starts with.
        private int GetBookmarkMark(WordDocument document, OfficeXmlNode bookmark, CancellationToken cancellationToken) {
            if (_bookmarkMarks.TryGetValue(bookmark, out int mark)) return mark;
            mark = _texts.Count;
            _texts.Add((string.Empty, Array.Empty<TextPart>(), mark));
            _bookmarkMarks.Add(bookmark, mark);
            if (FindBookmarkTarget() is { Run.Exists: true } target) {
                if (target.Break >= 0) AddBreakMark((target.Run, target.Break), GetMark(mark), after: false);
                else AddMark(target.Run, GetMark(mark) + (target.AtEnd ? NativeReviewMarkup.BalloonEndSuffix : NativeReviewMarkup.BalloonStartSuffix));
            }
            return mark;

            (OfficeXmlNode Run, int Break, bool AtEnd)? FindBookmarkTarget() {
                string? id = bookmark.WAttr("id");
                (OfficeXmlNode Run, int Break, bool AtEnd)? first = null;
                bool ended = false;
                OfficeXmlNode paragraph = bookmark.Ancestor(WordXml.W, "p");
                bool passed = paragraph.IsNone;
                if (passed) paragraph = FindNextParagraph(bookmark, id, ref ended);
                while (paragraph.Exists) {
                    cancellationToken.ThrowIfCancellationRequested();
                    // A paragraph can hold many bookmarks.
                    if (_bookmarked.Paragraph != paragraph) _bookmarked = (paragraph, ReadRuns(document, paragraph));
                    List<RunPiece> pieces = _bookmarked.Pieces;
                    int index = 0;
                    (OfficeXmlNode Run, int Break, bool AtEnd) last = (paragraph, -1, false);
                    foreach (OfficeXmlNode node in paragraph.DescendantElements()) {
                        passed |= node == bookmark;
                        if (passed && IsEnd(node)) {
                            if (first != null) return first;
                            ended = true;
                        }
                        for (; index < pieces.Count && pieces[index].Run == node; index++) {
                            // Spaces and line breaks are on the page of the word or break after them, and at the end of the paragraph of the one before.
                            if (!IsBlank(pieces[index])) last = (node, pieces[index].Break, true);
                            if (!passed) continue;
                            int shown = index;
                            while (shown < pieces.Count && IsBlank(pieces[shown])) shown++;
                            (OfficeXmlNode Run, int Break, bool AtEnd) target = shown < pieces.Count ? (pieces[shown].Run, pieces[shown].Break, false) : last;
                            first ??= target;
                            if (ended) return first;
                            if (!pieces[index].EndsPage) return target;
                        }
                    }
                    first ??= last;
                    if (!ended) paragraph = FindNextParagraph(paragraph, id, ref ended);
                    if (ended) return first;
                    passed = true;
                }
                return first;

                static bool IsBlank(RunPiece piece) => !piece.IsBreak && string.IsNullOrWhiteSpace(piece.Text);
                bool IsEnd(OfficeXmlNode node) => node.IsW("bookmarkEnd") && node.WAttr("id") == id;
            }
        }

        // Ends at the end of the bookmark with that identifier.
        private static OfficeXmlNode FindNextParagraph(OfficeXmlNode node, string? bookmark, ref bool ended) {
            for (OfficeXmlNode block = node; block.Exists && !block.IsW("body"); block = block.Parent) {
                for (OfficeXmlNode next = block.NextSibling; next.Exists; next = next.NextSibling) {
                    if (next.IsW("bookmarkEnd") && next.WAttr("id") == bookmark) ended = true;
                    if ((next.IsW("p") ? next : next.DescendantElements().FirstOrDefault(inner => inner.IsW("p"))) is { Exists: true } paragraph) return paragraph;
                }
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
            List<RunPiece> pieces = ReadRuns(document, paragraph);
            if (wanted) AddParagraphText(style!, paragraph, pieces);
            bool blank = HasNoText(pieces);
            // Neighbouring runs of one character style are one text, whatever else formats them.
            for (int start = 0, end; start < pieces.Count; start = end) {
                string? own = GetCharacterStyle(pieces[start]);
                for (end = start + 1; end < pieces.Count && GetCharacterStyle(pieces[end]) == own;) end++;
                if (own == null || !targets.Contains(own)) continue;
                int text = AddCharacterText(own, pieces.GetRange(start, end - start));
                // Spaces alone are a text too, which a field shows as nothing.
                if (blank) AddMark(paragraph, GetMark(text));
            }

            static string? GetCharacterStyle(RunPiece piece) => piece.Run.WChild("rPr").WChild("rStyle").WAttr("val");
        }

        private static bool HasNoText(List<RunPiece> pieces) => pieces.All(piece => piece.IsBreak || string.IsNullOrWhiteSpace(piece.Text));

        // A paragraph is on every page that shows a part of it. The breaks it starts with only begin it, and its mark ends it.
        private void AddParagraphText(string style, OfficeXmlNode paragraph, List<RunPiece> pieces) {
            int text = AddText(style, pieces);
            bool leading = true;
            for (int index = 0; index < pieces.Count; index++) {
                RunPiece piece = pieces[index];
                if (piece.IsBreak) AddBreakMark((piece.Run, piece.Break), GetMark(text, begins: leading && index < pieces.Count - 1), after: false);
                else {
                    leading = false;
                    AddMark(piece.Run, GetMark(text));
                }
            }
            if (HasNoText(pieces)) AddMark(paragraph, GetMark(text));
        }

        // On the page after a break, a text of a character style starts with what stands there.
        private int AddCharacterText(string style, List<RunPiece> pieces) {
            int whole = AddText(style, pieces), current = whole;
            bool marked = false;
            for (int index = 0; index < pieces.Count; index++) {
                RunPiece piece = pieces[index];
                if (!piece.IsBreak) {
                    if (!marked) AddMark(piece.Run, GetMark(whole) + NativeReviewMarkup.BalloonStartSuffix);
                    marked = true;
                    continue;
                }
                AddBreakMark((piece.Run, piece.Break), GetMark(current), after: false);
                if (!marked || index == pieces.Count - 1) continue;
                current = AddText(style, pieces, index + 1, whole);
                AddBreakMark((piece.Run, piece.Break), GetMark(current), after: true);
            }
            return whole;
        }

        // Keeps no more of the text than a field can show, as a text can have a rest for each of many pages.
        private int AddText(string style, List<RunPiece> pieces, int start = 0, int? whole = null) {
            var parts = new List<TextPart>();
            int length = 0;
            for (int index = start; index < pieces.Count && length <= LongestResult; index++) {
                RunPiece piece = pieces[index];
                // The number of a page reference takes the place of the text of its run.
                PdfCore.PdfPageNumberText? number = null;
                if (!piece.IsBreak) _pageNumbers.TryGetValue(piece.Run, out number);
                if (parts.Count == 0 && number == null && piece.Text.Trim(' ', '\t').Length == 0) continue;
                parts.Add(new TextPart(piece.Text, number));
                length += number == null && parts.Count > 1 ? piece.Text.Length : 1;
            }
            _texts.Add((style, parts, whole ?? _texts.Count));
            return _texts.Count - 1;
        }

        // The runs that the body draws text of. Their text is that of the page, without field codes and what a tracked change removed.
        // Word leaves the state of a check box or drop-down field out of a STYLEREF result.
        private static List<RunPiece> ReadRuns(WordDocument document, OfficeXmlNode paragraph) {
            WordParagraph view = document.ParagraphView(paragraph);
            var sources = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            var pieces = new List<RunPiece>();
            // Only the paragraphs of the body itself end a page or a column.
            bool flows = !paragraph.Ancestors().Any(ancestor => ancestor.IsW("tc") || ancestor.IsW("txbxContent"));
            foreach (WordParagraph run in GetNativeRuns(view, includeInlineContentControls: true, sources)) {
                if (IsNativeHiddenTextRun(run, view)) continue;
                OfficeXmlNode node = sources.TryGetValue(run.RunNode(), out OfficeXmlNode source) ? source : run.RunNode();
                if (IsNativeFormFieldState(run)) {
                    pieces.Add(new RunPiece(node, string.Empty, FieldState: run.Text));
                    continue;
                }
                var text = new StringBuilder();
                int breaks = 0;
                foreach (OfficeXmlNode child in run.EffectiveRunContentNodes()) {
                    if (flows && IsNativeFlowBreak(child)) {
                        EndText();
                        pieces.Add(new RunPiece(node, " ", breaks++, child.WAttr("type") == "page"));
                    } else {
                        text.Append(child.IsW("t") ? WordXml.VisibleText(child) : child.IsW("tab") ? "\t" : child.IsW("noBreakHyphen") ? "\u2011" :
                            IsNativeFlowBreak(child) ? " " : child.IsW("br") || child.IsW("cr") ? "\n" : string.Empty);
                    }
                }
                EndText();

                void EndText() {
                    if (text.Length > 0) pieces.Add(new RunPiece(node, text.ToString()));
                    text.Clear();
                }
            }
            return pieces;
        }

        private static string GetMark(int text, bool begins = false) => PdfCore.PdfTextRun.PageMarkPrefix + (2 * text + (begins ? 1 : 0)).ToString(CultureInfo.InvariantCulture);

        private void AddMark(OfficeXmlNode node, string mark) {
            string? marks = _marks.TryGetValue(node, out string? existing) ? existing : null;
            if (marks == null || marks != mark && !marks.EndsWith("," + mark, StringComparison.Ordinal)) _marks[node] = Join(marks, mark);
        }

        private void AddBreakMark((OfficeXmlNode Run, int Break) place, string mark, bool after) {
            (string? Before, string? After) marks = _breakMarks.TryGetValue(place, out (string? Before, string? After) existing) ? existing : default;
            _breakMarks[place] = after ? marks with { After = Join(marks.After, mark) } : marks with { Before = Join(marks.Before, mark) };
        }

        private static string Join(string? marks, string mark) => marks == null ? mark : marks + "," + mark;

        /// <summary>The anchors of the pages that a page or column break ends and starts.</summary>
        internal (string? Before, string? After) GetBreakAnchors((OfficeXmlNode Run, int Break) place) =>
            !_breakMarks.TryGetValue(place, out (string? Before, string? After) marks) ? default : (GetAnchor(marks.Before), GetAnchor(marks.After));

        private static string? GetAnchor(string? marks) => marks == null ? null : NativeReviewMarkup.CommentAnchorPrefix + marks;

        /// <summary>Adds the marks of a run, or of a paragraph without text, to the anchor it has.</summary>
        internal string? AddMarks(string? anchor, OfficeXmlNode node) => !_marks.TryGetValue(node, out string? marks) ? anchor
            : anchor == null ? NativeReviewMarkup.CommentAnchorPrefix + marks
            : anchor + (anchor.IndexOf(NativeReviewMarkup.CommentAnchorPrefix, StringComparison.Ordinal) >= 0 ? "," : ";" + NativeReviewMarkup.CommentAnchorPrefix) + marks;

        /// <summary>
        /// The result of a field on a page: the first text of its style that is shown there, or with <c>\l</c> the last one that begins
        /// there. A page without any shows the nearest text before it, and otherwise the nearest after it. Null when the field keeps its
        /// stored result, also where the document has no text of the style, which Word reports as an error.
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
            StyledPage? here = position < styled.Count && styled[position].Page == page ? styled[position] : null;
            int found = here is { } shown && (last ? shown.Last : shown.First) is var own and >= 0 ? own : position > 0 ? styled[position - 1].Last : styled[position].Begun;
            // Only the first text of a page can be the rest of one.
            if (last || found != here?.First) found = _texts[found].Whole;
            // The breaks and spaces at the ends of a text are not part of it.
            string text = string.Concat(_texts[found].Text).Trim(' ', '\t');
            if (text.Length > LongestResult) text = text.Substring(0, char.IsHighSurrogate(text[LongestResult - 1]) ? LongestResult - 1 : LongestResult);
            return format(text);
        }

        /// <summary>
        /// The first text of a style that a page shows, or a negative number when it only holds the breaks that begin one, and the first
        /// and the last text that is there at all.
        /// </summary>
        private readonly record struct StyledPage(int Page, int First, int Begun, int Last);

        private IReadOnlyList<IReadOnlyList<int>>? _indexedPages;
        private readonly Dictionary<string, List<StyledPage>> _pagesByStyle = new(StringComparer.Ordinal);

        /// <summary>The pages that hold text of each style, in order. The pages of one layout pass are read once for all its fields.</summary>
        private Dictionary<string, List<StyledPage>> IndexPages(IReadOnlyList<IReadOnlyList<int>> pages) {
            if (ReferenceEquals(pages, _indexedPages)) return _pagesByStyle;
            _pagesByStyle.Clear();
            for (int page = 0; page < pages.Count; page++) {
                foreach (int mark in pages[page]) {
                    int text = mark / 2, shown = mark % 2 == 0 ? text : -1;
                    if (text >= _texts.Count) continue;
                    string style = _texts[text].Style;
                    if (!_pagesByStyle.TryGetValue(style, out List<StyledPage>? styled)) _pagesByStyle.Add(style, styled = new List<StyledPage>());
                    if (styled.Count > 0 && styled[styled.Count - 1] is var known && known.Page == page)
                        styled[styled.Count - 1] = new StyledPage(page, shown < 0 ? known.First : known.First < 0 ? shown : Math.Min(known.First, shown),
                            Math.Min(known.Begun, text), Math.Max(known.Last, text));
                    else styled.Add(new StyledPage(page, shown, text, text));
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
