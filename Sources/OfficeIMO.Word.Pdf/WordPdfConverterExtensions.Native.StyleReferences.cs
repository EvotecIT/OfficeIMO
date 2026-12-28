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

        private static readonly Regex PageFieldCode = new("^\\s*PAGEREF\\s+(?:\"(?<name>[^\"]*)\"|(?<name>[^\\s\"\\\\]+))(?:\\s*\\\\(?:h|\\*\\s*\\w+))*\\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private readonly Dictionary<OfficeXmlNode, (PdfCore.PdfPageNumberText Number, string Before, string After)> _pageNumbers = new();

        // The styled texts of the body in document order, and an empty one for each bookmark.
        private readonly List<(string Style, string Text)> _texts = new();
        private readonly Dictionary<OfficeXmlNode, string> _marks = new();
        // By the name a field gives; null for a style the document does not have.
        private readonly Dictionary<string, string?> _styles = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Reads the text the document's running fields refer to, or returns null when there are no such fields.</summary>
        internal static NativeStyleReferences? Read(WordDocument document, CancellationToken cancellationToken) {
            var references = new NativeStyleReferences();
            foreach (OfficeXmlNode story in document.HeaderFooterRootNodes()) {
                foreach (OfficeXmlNode paragraph in story.DescendantElements().Where(node => node.IsW("p"))) {
                    string code = string.Concat(paragraph.DescendantElements().Select(node => node.IsW("instrText") ? node.InnerText
                        : node.IsW("fldChar") ? "\n" : node.IsW("fldSimple") ? "\n" + node.WAttr("instr") + "\n" : string.Empty));
                    if (code.IndexOf("STYLEREF", StringComparison.OrdinalIgnoreCase) < 0) continue;
                    foreach (string field in code.Split('\n'))
                        if (FieldCode.Match(field) is { Success: true } match && !references._styles.ContainsKey(match.Groups["name"].Value))
                            references._styles.Add(match.Groups["name"].Value, FindStyle(document, match.Groups["name"].Value));
                }
            }
            references.ReadPageFields(document, cancellationToken);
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

        internal IReadOnlyList<PdfCore.PdfPageNumberText> PageNumbers => _pageNumbers.Values.Select(entry => entry.Number).ToArray();

        /// <summary>Shows the page of a PAGEREF field's bookmark in place of the number its result stores, between the other text of the run.</summary>
        internal PdfCore.PdfTextRun ShowPageNumber(PdfCore.PdfTextRun run, OfficeXmlNode node, bool capitals) {
            if (!_pageNumbers.TryGetValue(node, out (PdfCore.PdfPageNumberText Number, string Before, string After) entry)) return run;
            PdfCore.PdfTextRun shown = run.WithPageNumber(entry.Number, entry.Before, entry.After, capitals);
            return run.Text == shown.Text ? shown : run;
        }

        // Word brings page references up to date while it lays out the pages. A field without a bookmark, with a switch that asks for
        // something else or with a result in several pieces keeps what it stores, as does one whose text was moved away.
        private void ReadPageFields(WordDocument document, CancellationToken cancellationToken) {
            var fields = new List<(string Bookmark, string Code, OfficeXmlNode Result, string Text)>();
            var bookmarks = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            // The fields that enclose the current text, with their code and the texts of their result.
            var open = new Stack<(StringBuilder Code, List<OfficeXmlNode> Result, bool Separated)>();
            OfficeXmlNode paragraph = default;
            foreach (OfficeXmlNode node in document.BodyNode().DescendantElements()) {
                if (node.IsW("p")) {
                    cancellationToken.ThrowIfCancellationRequested();
                    paragraph = node;
                    open.Clear();
                } else if (node.IsW("bookmarkStart")) {
                    if (node.WAttr("name") is { Length: > 0 } name && !bookmarks.TryGetValue(name, out _)) bookmarks[name] = node;
                } else if (node.IsW("fldSimple")) {
                    Add(node.WAttr("instr") ?? string.Empty, node.WElements("r").SelectMany(run => run.WElements("t")).ToList());
                } else if (node.IsW("instrText") && open.Count > 0 && !open.Peek().Separated) {
                    open.Peek().Code.Append(node.InnerText);
                } else if (node.IsW("t") && open.Count > 0 && open.Peek().Separated) {
                    open.Peek().Result.Add(node);
                } else if (node.IsW("fldChar")) {
                    string? type = node.WAttr("fldCharType");
                    if (type == "begin") open.Push((new StringBuilder(), new List<OfficeXmlNode>(), false));
                    else if (open.Count > 0) {
                        (StringBuilder code, List<OfficeXmlNode> result, _) = open.Pop();
                        if (type == "separate") open.Push((code, result, true));
                        else Add(code.ToString(), result);
                    }
                }
            }
            foreach ((string bookmark, string code, OfficeXmlNode result, string text) in fields) {
                if (!bookmarks.TryGetValue(bookmark, out OfficeXmlNode target)) continue;
                // The run can hold text beside the field.
                OfficeXmlNode run = result.Parent;
                List<OfficeXmlNode> content = run.Elements().ToList();
                int position = content.IndexOf(result);
                _pageNumbers[run] = (new PdfCore.PdfPageNumberText(GetBookmarkMark(document, bookmark, target), MapNativePageNumberFieldStyle(code), text),
                    ReadText(content.Take(position)), ReadText(content.Skip(position + 1)));
            }

            void Add(string code, List<OfficeXmlNode> result) {
                if (result.Count == 1 && result[0].Ancestor(WordXml.W, "moveFrom").IsNone && PageFieldCode.Match(code) is { Success: true } match && WordXml.VisibleText(result[0]) is { Length: > 0 } text)
                    fields.Add((match.Groups["name"].Value, code, result[0], text));
            }
        }

        private readonly Dictionary<string, int> _bookmarkMarks = new(StringComparer.OrdinalIgnoreCase);

        // The page of a bookmark is that of the text after it, at the end of a paragraph that of the text before it.
        private int GetBookmarkMark(WordDocument document, string name, OfficeXmlNode bookmark) {
            if (_bookmarkMarks.TryGetValue(name, out int mark)) return mark;
            OfficeXmlNode paragraph = bookmark.Ancestor(WordXml.W, "p");
            if (paragraph.IsNone)
                for (OfficeXmlNode next = bookmark.NextSibling; next.Exists && paragraph.IsNone; next = next.NextSibling)
                    paragraph = next.IsW("p") ? next : next.DescendantElements().FirstOrDefault(node => node.IsW("p"));
            OfficeXmlNode target = paragraph;
            if (paragraph.Exists) {
                var drawn = new HashSet<OfficeXmlNode>(ReadRuns(document, paragraph).Select(run => run.Run));
                bool passed = bookmark.Ancestor(WordXml.W, "p").IsNone;
                foreach (OfficeXmlNode node in paragraph.DescendantElements()) {
                    passed |= node == bookmark;
                    if (!drawn.Contains(node)) continue;
                    target = node;
                    if (passed) break;
                }
            }
            mark = _texts.Count;
            if (target.Exists) Add(string.Empty, string.Empty, target);
            else _texts.Add((string.Empty, string.Empty));
            _bookmarkMarks.Add(name, mark);
            return mark;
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
            var whole = new StringBuilder();
            OfficeXmlNode first = default;
            // Neighbouring runs of one character style are one text, whatever else formats them.
            string? stretchStyle = null;
            OfficeXmlNode stretchStart = default;
            var stretch = new StringBuilder();
            foreach ((OfficeXmlNode run, string text) in ReadRuns(document, paragraph)) {
                if (first.IsNone) first = run;
                whole.Append(text);
                string? own = run.WChild("rPr").WChild("rStyle").WAttr("val");
                if (own != stretchStyle) {
                    EndStretch();
                    stretchStyle = own;
                    stretchStart = run;
                }
                stretch.Append(text);
            }
            EndStretch();
            if (wanted) Add(style!, whole.ToString(), first.Exists ? first : paragraph);

            void EndStretch() {
                if (stretchStyle != null && targets.Contains(stretchStyle) && stretch.Length > 0) Add(stretchStyle, stretch.ToString(), stretchStart);
                stretch.Clear();
            }
        }

        // The runs that the body draws text of. Their text is that of the page, without field codes and what a tracked change removed.
        // Word leaves the state of a check box or drop-down field out of a STYLEREF result.
        private static List<(OfficeXmlNode Run, string Text)> ReadRuns(WordDocument document, OfficeXmlNode paragraph) {
            WordParagraph view = document.ParagraphView(paragraph);
            var sources = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            var runs = new List<(OfficeXmlNode Run, string Text)>();
            foreach (WordParagraph run in GetNativeRuns(view, includeInlineContentControls: true, sources)) {
                string text = ReadText(run.EffectiveRunContentNodes());
                if (text.Length == 0 || IsNativeHiddenTextRun(run, view)) continue;
                if (IsNativeFormFieldState(run)) text = string.Empty;
                runs.Add((sources.TryGetValue(run.RunNode(), out OfficeXmlNode source) ? source : run.RunNode(), text));
            }
            return runs;
        }

        private static string ReadText(IEnumerable<OfficeXmlNode> content) => string.Concat(content.Select(child =>
            child.IsW("t") ? WordXml.VisibleText(child) : child.IsW("tab") ? "\t" : child.IsW("noBreakHyphen") ? "\u2011" : child.IsW("br") || child.IsW("cr") ? " " : string.Empty));

        private void Add(string style, string text, OfficeXmlNode start) {
            string mark = PdfCore.PdfTextRun.PageMarkPrefix + _texts.Count.ToString(CultureInfo.InvariantCulture) + NativeReviewMarkup.BalloonStartSuffix;
            _marks[start] = _marks.TryGetValue(start, out string? existing) ? existing + "," + mark : mark;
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
            int page = context.DocumentPageNumber - 1;
            int? found = page < pages.Count ? Find(pages[page], last) : null;
            for (int before = Math.Min(page, pages.Count) - 1; found == null && before >= 0; before--) found = Find(pages[before], last: true);
            for (int after = page + 1; found == null && after < pages.Count; after++) found = Find(pages[after], last: false);
            return found is { } index ? format(_texts[index].Text) : null;

            int? Find(IReadOnlyList<int> marks, bool last) {
                for (int position = 0; position < marks.Count; position++) {
                    int mark = marks[last ? marks.Count - 1 - position : position];
                    if (mark < _texts.Count && _texts[mark].Style == style) return mark;
                }
                return null;
            }
        }
    }

    /// <summary>The anchor of a paragraph's mark, which stands for a paragraph without text.</summary>
    private static string? GetNativeMarkAnchor(OfficeXmlNode paragraph) {
        string? anchor = CurrentNativeReviewMarkup?.GetMarkAnchor(paragraph);
        return CurrentNativeStyleReferences is { } references ? references.AddMarks(anchor, paragraph) : anchor;
    }
}
