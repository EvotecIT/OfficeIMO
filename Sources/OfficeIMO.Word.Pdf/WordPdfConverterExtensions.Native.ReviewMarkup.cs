using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static readonly AsyncLocal<NativeReviewMarkup?> NativeReviewMarkupScope = new();

        private static NativeReviewMarkup? CurrentNativeReviewMarkup => NativeReviewMarkupScope.Value;

        /// <summary>
        /// Opens the review markup of one conversion: reviewer colours, change bars and, in the All Markup view of a
        /// document with comments, the markup pane.
        /// </summary>
        private static IDisposable UseNativeReviewMarkup(WordDocument document, WordPdfExportOptions options) =>
            UseNativeReviewMarkup(options.Markup == WordPdfMarkupView.Final ? null
                : new NativeReviewMarkup(document, options.Markup, options.WordEdition));

        private static IDisposable UseNativeReviewMarkup(NativeReviewMarkup? markup) {
            NativeReviewMarkup? previous = NativeReviewMarkupScope.Value;
            NativeReviewMarkupScope.Value = markup;
            return new NativeReviewMarkupRestore(previous);
        }

        private sealed class NativeReviewMarkupRestore : IDisposable {
            private readonly NativeReviewMarkup? _previous;
            private bool _disposed;

            internal NativeReviewMarkupRestore(NativeReviewMarkup? previous) => _previous = previous;

            public void Dispose() {
                if (_disposed) return;
                _disposed = true;
                NativeReviewMarkupScope.Value = _previous;
            }
        }

        /// <summary>Marks a body run with its comment highlight and the anchors the markup pane and change bars need.</summary>
        private static PdfCore.PdfTextRun ApplyNativeReviewMarkup(PdfCore.PdfTextRun run, WordParagraph source) {
            NativeReviewMarkup? markup = CurrentNativeReviewMarkup;
            if (markup == null || run.InlineElement != null) return run;
            return markup.Apply(run, source.RunNode());
        }

        /// <summary>
        /// Keeps the anchor of a comment's balloon on the last word of the text that carries it, so text that runs over
        /// two pages draws the balloon once.
        /// </summary>
        private static List<PdfCore.PdfTextRun> KeepNativeBalloonAnchorAtEnd(List<PdfCore.PdfTextRun> runs) {
            HashSet<string>? kept = null;
            for (int index = runs.Count - 1; index >= 0; index--) {
                PdfCore.PdfTextRun run = runs[index];
                if (!NativeReviewMarkup.HoldsBalloonAnchor(run.LayoutAnchor) || string.IsNullOrWhiteSpace(run.Text)) continue;
                // The pieces of one source run carry the same anchor.
                int word = (kept ??= new HashSet<string>(StringComparer.Ordinal)).Add(run.LayoutAnchor!) ? run.Text.TrimEnd().LastIndexOf(' ') + 1 : run.Text.Length;
                if (word == 0) continue;
                runs[index] = run.WithText(run.Text.Substring(0, word)).WithLayoutAnchor(NativeReviewMarkup.WithoutBalloonAnchor(run.LayoutAnchor!));
                if (word < run.Text.Length) runs.Insert(index + 1, run.WithText(run.Text.Substring(word)));
            }
            return runs;
        }

        /// <summary>The revision colour Word gives <paramref name="revision"/>'s author.</summary>
        private static string GetNativeRevisionColor(OfficeXmlNode revision) =>
            CurrentNativeReviewMarkup?.GetAuthorColor(revision.WAttr("author")) ?? NativeReviewMarkup.AuthorPalette[0];

        /// <summary>Remembers that a revision run drawn as markup stands for <paramref name="source"/>.</summary>
        private static void MapNativeRevisionMarkupRun(OfficeXmlNode source, OfficeXmlNode markupRun, bool reuse) =>
            CurrentNativeReviewMarkup?.MapRevisionRun(source, markupRun, reuse);

        /// <summary>Installs the page overlay when the view draws change bars or the markup pane.</summary>
        private static void ConfigureNativeReviewMarkupOverlay(PdfCore.PdfCreateOptions options) {
            NativeReviewMarkup? markup = CurrentNativeReviewMarkup;
            if (markup != null && markup.HasMarkup) options.PageOverlay = markup.CreatePageOverlay;
        }

        /// <summary>Lays out the comment balloon text with the document's resolved defaults.</summary>
        private static void PrepareNativeReviewMarkupBalloons(NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) =>
            CurrentNativeReviewMarkup?.PrepareBalloons(nativeDefaults, nativeFontMap);

        private sealed class NativeReviewMarkup {
            // Word picks each reviewer's colour from this palette; the order it assigns them differs between
            // sessions, so reviewers take them in order of their first revision or comment.
            internal static readonly string[] AuthorPalette = {
                "D13438", "0078D4", "038387", "B146C2", "CA5010", "4E6AED", "0B6A0B", "881798", "6D5700", "8E562E", "CC3595", "005B70"
            };
            private const string UnknownAuthorColor = "605E5C";
            // Comment ids are numbers, so a deleted cell's balloon id cannot collide with one.
            private const string DeletedCellPrefix = "cellDel";
            private const string RevisionAnchor = "r";
            // Unrevised text, marked when the document has revisions so change bars break around it.
            private const string PlainAnchor = "p";
            private const string CommentAnchorPrefix = "c=";
            // Marks the one run whose last line a Word for Windows balloon hangs from.
            private const string BalloonAnchorSuffix = "!";

            internal static bool HoldsBalloonAnchor(string? anchor) =>
                anchor != null && anchor.IndexOf(CommentAnchorPrefix, StringComparison.Ordinal) is >= 0 and int start && anchor.IndexOf(BalloonAnchorSuffix, start, StringComparison.Ordinal) >= 0;

            internal static string WithoutBalloonAnchor(string anchor) {
                int start = anchor.IndexOf(CommentAnchorPrefix, StringComparison.Ordinal) + CommentAnchorPrefix.Length;
                return anchor.Substring(0, start) + string.Join(",", anchor.Substring(start).Split(',').Where(id => !id.EndsWith(BalloonAnchorSuffix, StringComparison.Ordinal)));
            }

            // Balloon and connector details both Words draw alike; NativeMarkupPaneLayout has the rest.
            private const double BalloonCornerRadius = 4D;
            private const double BalloonBorderWidth = 0.48D;
            private const double ConnectorWidth = 0.24D;
            private const double ConnectorReach = 4.4D;
            private const double ConnectorBalloonDrop = 6D;
            private const double ChangeBarWidth = 0.75D;
            private static readonly OfficeColor PaneColor = OfficeColor.FromRgb(0xF2, 0xF2, 0xF2);
            private static readonly OfficeColor ResolvedTextColor = OfficeColor.FromRgb(0xBF, 0xBF, 0xBF);

            private readonly WordPdfMarkupView _view;
            private readonly NativeMarkupPaneLayout _layout;
            private readonly string _labelFont;
            // The size Word for Windows writes balloon text in; null keeps the comment's own size, as Word for Mac does.
            private readonly double? _balloonFontSize;
            private readonly Dictionary<string, int> _authors = new(StringComparer.Ordinal);
            private readonly Dictionary<OfficeXmlNode, string> _runAnchors = new();
            private readonly Dictionary<OfficeXmlNode, string> _highlightedRuns = new();
            private readonly Dictionary<string, List<OfficeXmlNode>> _coveredRuns = new(StringComparer.Ordinal);
            private readonly HashSet<string> _points = new(StringComparer.Ordinal);
            private readonly Dictionary<string, string> _borrowedAnchors = new(StringComparer.Ordinal);
            private readonly Dictionary<string, string> _parentIds = new(StringComparer.Ordinal);
            private readonly HashSet<string> _leadingPoints = new(StringComparer.Ordinal);
            private readonly Dictionary<OfficeXmlNode, OfficeXmlNode> _revisionRuns = new();
            private readonly Dictionary<OfficeXmlNode, OfficeXmlNode> _markupRuns = new();
            private readonly Dictionary<string, NativeComment> _comments = new(StringComparer.Ordinal);
            private readonly Dictionary<string, NativeComment> _deletedCells = new(StringComparer.Ordinal);
            private bool _hasRevisions;

            internal NativeReviewMarkup(WordDocument document, WordPdfMarkupView view, WordPdfWordEdition layout) {
                _view = view;
                _layout = NativeMarkupPaneLayout.For(layout);
                _labelFont = NativeMacBalloonLabelFont;
                if (_layout.IsWindows) (_labelFont, _balloonFontSize) = GetNativeBalloonTextStyle(document);
                Scan(document);
            }

            /// <summary>True when the output needs a page overlay: change bars or the markup pane.</summary>
            internal bool HasMarkup => _hasRevisions || ShowsPane;

            // The pane opens for the balloons it draws: comments, and a "Deleted Cells" balloon for each deleted table cell.
            private bool ShowsPane => _view == WordPdfMarkupView.AllMarkup && (_comments.Count > 0 || _deletedCells.Count > 0);

            /// <summary>The number of comments, replies included, drawn in the markup pane.</summary>
            internal int ShownCommentCount => ShowsPane ? _comments.Count : 0;

            /// <summary>True when the markup pane draws the comment with this id.</summary>
            internal bool IsCommentShown(string id) => ShowsPane && _comments.ContainsKey(id);

            /// <summary>True for the All Markup view, where the markup pane draws the comments it can.</summary>
            internal bool ShowsCommentsInPane => _view == WordPdfMarkupView.AllMarkup;

            /// <summary>The paragraphs the markup pane lays out, so their fonts can be registered with the document's.</summary>
            internal IEnumerable<WordParagraph> BalloonParagraphs => ShowsPane
                ? _comments.Values.SelectMany(comment => comment.Source.Paragraphs)
                : Enumerable.Empty<WordParagraph>();

            /// <summary>The balloon labels' font when the pane is drawn, so it can be registered with the document's.</summary>
            internal string? BalloonLabelFont => ShowsPane && _layout.IsWindows ? _labelFont : null;

            internal string GetAuthorColor(string? author) {
                if (string.IsNullOrEmpty(author)) return UnknownAuthorColor;
                if (!_authors.TryGetValue(author!, out int index)) {
                    index = _authors.Count;
                    _authors[author!] = index;
                }
                return AuthorPalette[index % AuthorPalette.Length];
            }

            internal void MapRevisionRun(OfficeXmlNode source, OfficeXmlNode markupRun, bool reuse) {
                if (source == markupRun) return;
                _revisionRuns[markupRun] = source;
                if (reuse) _markupRuns[source] = markupRun;
            }

            internal OfficeXmlNode GetMarkupRun(OfficeXmlNode source) =>
                _markupRuns.TryGetValue(source, out OfficeXmlNode markupRun) ? markupRun : default;

            /// <summary>Whether a run is inserted and not deleted again.</summary>
            internal bool IsInserted(OfficeXmlNode runNode) {
                OfficeXmlNode source = _revisionRuns.TryGetValue(runNode, out OfficeXmlNode original) ? original : runNode;
                bool inserted = false;
                foreach (OfficeXmlNode ancestor in source.Ancestors()) {
                    if (ancestor.IsW("p")) break;
                    if (ancestor.IsW("del") || ancestor.IsW("moveFrom")) return false;
                    inserted |= ancestor.IsW("ins") || ancestor.IsW("moveTo");
                }
                return inserted;
            }

            private void Scan(WordDocument document) {
                // Change bars mark revisions in every rendered story: the body, active headers and footers, and notes.
                foreach (OfficeXmlNode root in EnumerateNativeRevisionRoots(document)) {
                    foreach (OfficeXmlNode element in root.DescendantElements()) {
                        if (element.NamespaceId != WordXml.W || element.LocalName is not ("ins" or "del" or "moveFrom" or "moveTo") ||
                            !element.IsTrackedChangeContainer()) continue;
                        GetAuthorColor(element.WAttr("author"));
                        _hasRevisions = true;
                    }
                }
                // Comments are drawn for the body; comments in other stories stay reported as omitted.
                OfficeXmlNode body = document.BodyNode();
                if (body.IsNone) return;
                bool pane = _view == WordPdfMarkupView.AllMarkup;
                Dictionary<string, WordComment> commentsById = pane
                    ? document.Comments.Where(comment => comment.Id != null).GroupBy(comment => comment.Id!, StringComparer.Ordinal)
                        .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal)
                    : new Dictionary<string, WordComment>(StringComparer.Ordinal);
                if (!_layout.IsWindows)
                    foreach (string id in FindCommentsCrossingTables(body)) commentsById.Remove(id);
                var open = new List<string>();
                var covered = new HashSet<string>(StringComparer.Ordinal);
                OfficeXmlNode previousTextRun = default;
                var pendingPoints = new List<string>();
                foreach (OfficeXmlNode element in body.DescendantElements()) {
                    if (element.NamespaceId != WordXml.W) continue;
                    switch (element.LocalName) {
                        case "commentRangeStart":
                            if (element.WAttr("id") is string startId && commentsById.ContainsKey(startId)) {
                                Register(startId, commentsById);
                                if (!open.Contains(startId)) open.Add(startId);
                            }
                            break;
                        case "commentRangeEnd":
                            if (element.WAttr("id") is string endId) open.Remove(endId);
                            break;
                        case "commentReference":
                            if (element.WAttr("id") is string referenceId && commentsById.ContainsKey(referenceId)) {
                                Register(referenceId, commentsById);
                                open.Remove(referenceId);
                                // A comment without commented text is anchored where its mark sits.
                                if (!covered.Contains(referenceId)) {
                                    _points.Add(referenceId);
                                    if (previousTextRun.Exists && previousTextRun.Ancestor(WordXml.W, "p") == element.Ancestor(WordXml.W, "p"))
                                        AddCommentAnchor(previousTextRun, referenceId, covered);
                                    else pendingPoints.Add(referenceId);
                                }
                            }
                            break;
                        case "r":
                            if (!HasNativeReviewText(element)) break;
                            foreach (string pending in pendingPoints) {
                                AddCommentAnchor(element, pending, covered);
                                _leadingPoints.Add(pending);
                            }
                            pendingPoints.Clear();
                            foreach (string id in open) {
                                AddCommentAnchor(element, id, covered);
                                if (!_highlightedRuns.ContainsKey(element)) _highlightedRuns[element] = id;
                            }
                            previousTextRun = element;
                            break;
                    }
                }
                if (pendingPoints.Count > 0 && previousTextRun.Exists)
                    foreach (string pending in pendingPoints) AddCommentAnchor(previousTextRun, pending, covered);
                _comments.Keys.Where(id => !covered.Contains(id)).ToList().ForEach(id => _comments.Remove(id));
                // A reply without a mark of its own in the text sits under the comment it answers.
                var byParagraph = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (WordComment comment in commentsById.Values)
                    if (comment.ParaId is string paraId && !byParagraph.ContainsKey(paraId)) byParagraph[paraId] = comment.Id!;
                foreach (WordComment comment in commentsById.Values)
                    if (comment.ParentParaId is string parentParaId && byParagraph.TryGetValue(parentParaId, out string? parentId) && parentId != comment.Id)
                        _parentIds[comment.Id!] = parentId;
                // Replies can answer replies, so repeat until every reply whose thread is shown has joined it.
                for (bool added = true; added;) {
                    added = false;
                    foreach (WordComment reply in commentsById.Values) {
                        if (_comments.ContainsKey(reply.Id!)) continue;
                        if (_parentIds.TryGetValue(reply.Id!, out string? parentId) && _comments.ContainsKey(parentId)) {
                            Register(reply.Id!, commentsById);
                            _borrowedAnchors[reply.Id!] = _borrowedAnchors.TryGetValue(parentId, out string? rootId) ? rootId : parentId;
                            added = true;
                        }
                    }
                }
                NumberComments();
                if (_layout.IsWindows) AddBalloonAnchors(document, covered);
                if (pane) AddDeletedCellBalloons(document, body);
            }

            // Word for Windows hangs a comment's balloon from the end of the first paragraph the comment covers, and a reply's
            // from the end of its own range, on that page only. Word for Mac follows the text to the last line on each page.
            // Only a run that paints text has a place on the page, so hidden runs and spaces hold no balloon.
            private void AddBalloonAnchors(WordDocument document, HashSet<string> covered) {
                foreach (string id in _coveredRuns.Keys.ToList()) {
                    List<OfficeXmlNode> runs = _coveredRuns[id];
                    List<OfficeXmlNode> painted = runs.Where(run => PaintsText(document, run)).ToList();
                    if (painted.Count == 0 && !runs.All(run => IsNativeHiddenRunContent(document, run))) {
                        // A comment on nothing but spaces hangs from the text before them.
                        OfficeXmlNode before = runs[0].Ancestor(WordXml.W, "p").DescendantElements().TakeWhile(element => element != runs[0])
                            .LastOrDefault(element => element.IsW("r") && PaintsText(document, element));
                        if (before.Exists) {
                            AddCommentAnchor(before, id, covered);
                            painted.Add(before);
                        }
                    }
                    if (painted.Count == 0) painted = runs;
                    OfficeXmlNode anchor = painted[painted.Count - 1];
                    if (!_parentIds.ContainsKey(id)) {
                        OfficeXmlNode firstParagraph = painted[0].Ancestor(WordXml.W, "p");
                        anchor = painted.TakeWhile(run => run.Ancestor(WordXml.W, "p") == firstParagraph).Last();
                    }
                    _runAnchors[anchor] += "," + id + BalloonAnchorSuffix;
                }
            }

            private static bool PaintsText(WordDocument document, OfficeXmlNode run) =>
                (run.WChild("tab").Exists || run.WChild("sym").Exists ||
                    run.Elements().Any(child => (child.IsW("t") || child.IsW("delText")) && !string.IsNullOrWhiteSpace(child.InnerText))) &&
                !IsNativeHiddenRunContent(document, run) && HasNativeFieldVisibleRunContent(run);

            // Word gives each deleted table cell a balloon of its own, anchored at the cell's first visible text: not
            // hidden, and not inside a field instruction. The cell's tcPrChange keeps the previous properties, so only
            // a cellDel in the current properties counts.
            private void AddDeletedCellBalloons(WordDocument document, OfficeXmlNode body) {
                var covered = new HashSet<string>(StringComparer.Ordinal);
                foreach (OfficeXmlNode cell in body.DescendantElements().Where(element => element.IsW("tc")).ToList()) {
                    OfficeXmlNode deleted = cell.WChild("tcPr").WChild("cellDel");
                    if (!deleted.Exists) continue;
                    OfficeXmlNode run = cell.DescendantElements()
                        .FirstOrDefault(element => element.IsW("r") && HasNativeReviewText(element) && element.Ancestor(WordXml.W, "tc") == cell &&
                            !IsNativeHiddenRunContent(document, element) && HasNativeFieldVisibleRunContent(element));
                    if (!run.Exists) continue;
                    string id = DeletedCellPrefix + _deletedCells.Count.ToString(CultureInfo.InvariantCulture);
                    string? author = deleted.WAttr("author");
                    GetAuthorColor(author);
                    _deletedCells[id] = new NativeComment(id, author, _deletedCells.Count);
                    AddCommentAnchor(run, id, covered);
                }
            }

            // A run's field markers apply in order, so a run that holds fldChar separate and then its result text
            // draws that text. Check the field state at each content child, after the markers before it.
            private static bool HasNativeFieldVisibleRunContent(OfficeXmlNode run) {
                foreach (OfficeXmlNode child in run.Elements()) {
                    if (child.IsW("rPr") || child.IsW("fldChar") || child.IsW("instrText") || child.IsW("delInstrText")) continue;
                    // Markup draws deleted text, so a deleted run still anchors the balloon.
                    if (WordConverterNodes.IsFieldVisibleBefore(child, includeRevisionContent: true)) return true;
                }
                return false;
            }

            // Word for Mac draws no balloon for a comment whose range crosses a table boundary: it starts in a table and ends
            // outside it, ends in a different table, or encloses a table. The comment stays in the document, but its
            // balloon, highlight and connector are left out of the export, and a document whose comments are all like
            // this gets no markup pane for them. Only a complete range counts: a start whose mark comes before any end
            // is a point comment, closed at its mark as the comment scan does.
            private static IEnumerable<string> FindCommentsCrossingTables(OfficeXmlNode body) {
                var starts = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
                var open = new HashSet<string>(StringComparer.Ordinal);
                var enclosing = new HashSet<string>(StringComparer.Ordinal);
                var crossing = new HashSet<string>(StringComparer.Ordinal);
                foreach (OfficeXmlNode element in body.DescendantElements()) {
                    if (element.NamespaceId != WordXml.W) continue;
                    switch (element.LocalName) {
                        case "tbl":
                            enclosing.UnionWith(open);
                            break;
                        case "commentReference":
                            if (element.WAttr("id") is string referenceId) open.Remove(referenceId);
                            break;
                        case "commentRangeStart":
                            if (element.WAttr("id") is string startId && !starts.ContainsKey(startId)) {
                                starts[startId] = element.Ancestor(WordXml.W, "tbl");
                                open.Add(startId);
                            }
                            break;
                        case "commentRangeEnd":
                            if (element.WAttr("id") is string endId && starts.TryGetValue(endId, out OfficeXmlNode startTable) && open.Remove(endId) &&
                                (enclosing.Contains(endId) || startTable != element.Ancestor(WordXml.W, "tbl"))) {
                                crossing.Add(endId);
                            }
                            break;
                    }
                }
                return crossing;
            }

            /// <summary>
            /// The number of body comments, replies included, that no markup view can show because their range, or the
            /// range of the comment they answer, crosses a table boundary. Comments the All Markup pane can draw are not
            /// counted in any view, so a reply with its own range under a crossing comment stays out of the subtotal.
            /// </summary>
            internal static int CountCommentsCrossingTables(WordDocument document, NativeReviewMarkup? markup, WordPdfWordEdition layout) {
                OfficeXmlNode body = document.BodyNode();
                if (body.IsNone || NativeMarkupPaneLayout.For(layout).IsWindows) return 0;
                var crossing = new HashSet<string>(FindCommentsCrossingTables(body), StringComparer.Ordinal);
                if (crossing.Count == 0) return 0;
                // Eligibility comes from the All Markup pane, not from the selected view, which may draw no balloons.
                NativeReviewMarkup pane = markup is { ShowsCommentsInPane: true } ? markup : new NativeReviewMarkup(document, WordPdfMarkupView.AllMarkup, layout);
                List<WordComment> comments = document.Comments.Where(comment => comment.Id != null).ToList();
                var byId = new Dictionary<string, WordComment>(StringComparer.Ordinal);
                var byParagraph = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (WordComment comment in comments) {
                    if (!byId.ContainsKey(comment.Id!)) byId[comment.Id!] = comment;
                    if (comment.ParaId is string paraId && !byParagraph.ContainsKey(paraId)) byParagraph[paraId] = comment.Id!;
                }
                // Each comment's classification is kept, so a long reply chain is walked once, not once per reply.
                var crossesById = new Dictionary<string, bool>(StringComparer.Ordinal);
                var path = new List<string>();
                var onPath = new HashSet<string>(StringComparer.Ordinal);
                bool Crosses(string id) {
                    path.Clear();
                    onPath.Clear();
                    bool result = false;
                    for (string? current = id; current != null;) {
                        if (crossesById.TryGetValue(current, out bool known)) {
                            result = known;
                            break;
                        }
                        // A parent chain that loops back on itself never reaches a crossing comment.
                        if (!onPath.Add(current)) break;
                        path.Add(current);
                        if (crossing.Contains(current)) {
                            result = true;
                            break;
                        }
                        current = byId.TryGetValue(current, out WordComment? comment) && comment.ParentParaId is string parentParaId &&
                            byParagraph.TryGetValue(parentParaId, out string? parentId) ? parentId : null;
                    }
                    foreach (string visited in path) crossesById[visited] = result;
                    return result;
                }
                int count = 0;
                foreach (WordComment comment in comments)
                    if (!pane.IsCommentShown(comment.Id!) && Crosses(comment.Id!)) count++;
                return count;
            }

            private static bool HasNativeReviewText(OfficeXmlNode run) =>
                run.WElements("t").Any(text => text.InnerText.Length > 0) || run.WElements("delText").Any(text => text.InnerText.Length > 0) ||
                run.WChild("tab").Exists || run.WChild("sym").Exists;

            private void Register(string id, Dictionary<string, WordComment> commentsById) {
                if (_comments.ContainsKey(id)) return;
                WordComment comment = commentsById[id];
                _comments[id] = new NativeComment(id, comment, _comments.Count);
                GetAuthorColor(comment.Author);
            }

            private void AddCommentAnchor(OfficeXmlNode run, string id, HashSet<string> covered) {
                covered.Add(id);
                if (_layout.IsWindows) {
                    if (!_coveredRuns.TryGetValue(id, out List<OfficeXmlNode>? runs)) _coveredRuns[id] = runs = new List<OfficeXmlNode>();
                    runs.Add(run);
                }
                _runAnchors.TryGetValue(run, out string? existing);
                var ids = existing == null ? new List<string>() : existing.Substring(CommentAnchorPrefix.Length).Split(',').ToList();
                if (!ids.Contains(id)) ids.Add(id);
                _runAnchors[run] = CommentAnchorPrefix + string.Join(",", ids);
            }

            // Word numbers comments in text order, each thread's replies straight after the comment that starts it.
            private void NumberComments() {
                var roots = new Dictionary<NativeComment, NativeComment>();
                foreach (NativeComment comment in _comments.Values) {
                    NativeComment root = comment;
                    var visited = new HashSet<string>(StringComparer.Ordinal) { comment.Id };
                    while (_parentIds.TryGetValue(root.Id, out string? parentId) && _comments.TryGetValue(parentId, out NativeComment? parent) && visited.Add(parentId))
                        root = parent;
                    if (root != comment) roots[comment] = root;
                }
                var sequence = new List<NativeComment>();
                foreach (NativeComment comment in _comments.Values.Where(comment => !roots.ContainsKey(comment)).OrderBy(comment => comment.Order)) {
                    sequence.Add(comment);
                    sequence.AddRange(roots.Where(pair => pair.Value == comment).Select(pair => pair.Key).OrderBy(reply => reply.Order));
                }
                for (int index = 0; index < sequence.Count; index++) {
                    NativeComment comment = sequence[index];
                    comment.Sequence = index + 1;
                    string initials = comment.Source.Initials ?? string.Empty;
                    string number = comment.Sequence.ToString(CultureInfo.InvariantCulture);
                    roots.TryGetValue(comment, out NativeComment? root);
                    comment.Label = root == null
                        ? initials + number
                        : _layout.IsWindows
                            ? initials + number + "R" + root.Sequence.ToString(CultureInfo.InvariantCulture)
                            : initials + root.Sequence.ToString(CultureInfo.InvariantCulture) + "R" + number;
                    comment.Resolved = (root?.Source.IsResolved ?? comment.Source.IsResolved) == true;
                }
            }

            internal PdfCore.PdfTextRun Apply(PdfCore.PdfTextRun run, OfficeXmlNode runNode) {
                OfficeXmlNode source = _revisionRuns.TryGetValue(runNode, out OfficeXmlNode original) ? original : runNode;
                bool revision = _revisionRuns.ContainsKey(runNode) || IsInRevision(runNode);
                string? comments = ShowsPane && _runAnchors.TryGetValue(source, out string? anchor) ? anchor : null;
                if (!revision && comments == null) return _hasRevisions ? run.WithLayoutAnchor(PlainAnchor) : run;
                string key = revision ? comments == null ? RevisionAnchor : RevisionAnchor + ";" + comments : comments!;
                PdfCore.PdfTextRun anchored = run.WithLayoutAnchor(key);
                // Only commented text is tinted; a comment without a range just anchors at its mark.
                if (comments != null && anchored.BackgroundColor == null && _highlightedRuns.TryGetValue(source, out string? highlightId) &&
                    _comments.TryGetValue(highlightId, out NativeComment? first)) {
                    anchored.SetBackgroundColor(first.Resolved ? ResolvedFill(AuthorColorOf(first)) : Tint(AuthorColorOf(first)));
                }
                return anchored;
            }

            private static bool IsInRevision(OfficeXmlNode run) {
                for (OfficeXmlNode ancestor = run.Parent; !ancestor.IsNone && !ancestor.IsW("p"); ancestor = ancestor.Parent) {
                    if (ancestor.IsTrackedChangeContainer()) return true;
                }
                return false;
            }

            private OfficeColor AuthorColorOf(NativeComment comment) => OfficeColor.Parse(GetAuthorColor(comment.Author), OfficeColorSyntax.Hex);

            internal void PrepareBalloons(NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
                if (!ShowsPane) return;
                foreach (NativeComment comment in _comments.Values) {
                    var runs = new List<PdfCore.PdfTextRun>();
                    bool firstParagraph = true;
                    // Comment paragraphs come back once per run; each paragraph is laid out once.
                    var seen = new HashSet<OfficeXmlNode>();
                    foreach (WordParagraph paragraph in comment.Source.Paragraphs) {
                        if (!seen.Add(paragraph.ParagraphNode)) continue;
                        List<PdfCore.PdfTextRun> paragraphRuns;
                        using (UseNativeReviewMarkup(null)) {
                            paragraphRuns = CreateNativeCellParagraphRuns(paragraph, null, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap);
                        }
                        if (!firstParagraph) runs.Add(new PdfCore.PdfTextRun("\n"));
                        firstParagraph = false;
                        runs.AddRange(paragraphRuns.Where(run => run.InlineElement == null && run.FormField == null));
                    }
                    if (_balloonFontSize.HasValue)
                        runs = runs.Select(run => run.WithScaledFontSize(
                            _balloonFontSize.Value / (run.FontSize?.ToPoints() ?? _balloonFontSize.Value), OfficeLength.Points(_balloonFontSize.Value))).ToList();
                    PdfCore.PdfTextRun? styleRun = runs.FirstOrDefault(run => run.Text.Trim().Length > 0);
                    double size = _balloonFontSize ?? (styleRun?.FontSize?.ToPoints()) ?? nativeDefaults.FontSize;
                    runs.Insert(0, CreateLabel("Commented [" + comment.Label + "]: ", size, nativeFontMap));
                    comment.Runs = runs;
                    comment.FallbackFontSize = OfficeLength.Points(_balloonFontSize ?? (nativeDefaults.FontSize > 0 ? nativeDefaults.FontSize : 10D));
                }
                foreach (NativeComment cell in _deletedCells.Values) {
                    cell.Runs = new List<PdfCore.PdfTextRun> { CreateLabel("Deleted Cells", _balloonFontSize ?? nativeDefaults.FontSize, nativeFontMap) };
                    cell.FallbackFontSize = OfficeLength.Points(_balloonFontSize ?? (nativeDefaults.FontSize > 0 ? nativeDefaults.FontSize : 10D));
                }
            }

            // Word writes balloon labels in bold, in Times New Roman on the Mac and in the Balloon Text font on Windows. The
            // Balloon Text font is used only when the export can embed it; otherwise the label falls back to Times New Roman.
            // The label takes the family that document text in Times New Roman resolves to, else a family the PDF settings
            // register or substitute for Times New Roman, else its standard font slot. The label is not document text, so it
            // adds no font of its own and reports no substitution. A slot without a font program is drawn unembedded, so when
            // the body font has one, as under a portable resource policy with only the body font registered, the label takes
            // the body font instead.
            private PdfCore.PdfTextRun CreateLabel(string text, double size, NativeFontMap nativeFontMap) {
                OfficeLength fontSize = OfficeLength.Points(size);
                if (nativeFontMap.TryGetNamedFontFamily(_labelFont, out string? family) ||
                    nativeFontMap.TryResolveConfiguredFontFamily(_labelFont, out family) ||
                    nativeFontMap.TryGetNamedFontFamily(NativeMacBalloonLabelFont, out family) ||
                    nativeFontMap.TryResolveConfiguredFontFamily(NativeMacBalloonLabelFont, out family)) {
                    return new PdfCore.PdfTextRun(text, bold: true, fontSize: fontSize, fontFamily: family);
                }
                PdfCore.PdfStandardFont font = TryResolveNativeMappedFont(NativeMacBalloonLabelFont, nativeFontMap, out PdfCore.PdfStandardFont mappedFont)
                    ? mappedFont : PdfCore.PdfStandardFont.TimesRoman;
                if (!nativeFontMap.HasEmbeddedFont(font) && nativeFontMap.DefaultFont is PdfCore.PdfStandardFont bodyFont &&
                    nativeFontMap.HasEmbeddedFont(bodyFont)) {
                    font = bodyFont;
                }
                return new PdfCore.PdfTextRun(text, bold: true, fontSize: fontSize, standardFont: font);
            }

            internal PdfCore.PdfPageOverlay? CreatePageOverlay(PdfCore.PdfPageOverlayContext page) {
                double pageWidth = page.PageWidth;
                double pageHeight = page.PageHeight;
                double scale = 1D;
                double left = 0D;
                double top = 0D;
                if (ShowsPane) {
                    scale = _layout.GetPageScale(pageWidth, page.MarginRight);
                    left = _layout.ContentLeft;
                    top = (pageHeight - scale * pageHeight) / 2D;
                }

                var content = new PdfCore.PdfPageCanvas();
                if (ShowsPane) {
                    double paneLeft = left + scale * (pageWidth - page.MarginRight + _layout.PaneGap);
                    // Word for Windows' pane can end a fraction of a point past the paper.
                    double paneWidth = Math.Min(scale * _layout.PaneWidth, pageWidth - paneLeft);
                    if (paneWidth > 0D)
                        content.Shape(Filled(OfficeShape.Rectangle(paneWidth, scale * pageHeight), PaneColor),
                            OfficeLength.Points(paneLeft), OfficeLength.Points(top));
                }
                DrawChangeBars(content, page, scale, left, top);
                if (ShowsPane) DrawBalloons(content, page, scale, left, top);
                if (content.Items.Count == 0) return null;
                // Review markup is not document content: tagged output marks it as an artifact.
                var canvas = new PdfCore.PdfPageCanvas();
                canvas.Artifact(artifact => artifact.AddItems(content.Items));
                return new PdfCore.PdfPageOverlay(scale, left, top, canvas.Items);
            }

            private static bool DrawChangeBars(PdfCore.PdfPageCanvas canvas, PdfCore.PdfPageOverlayContext page, double scale, double left, double top) {
                var lines = new List<(double Top, double Bottom)>();
                var plain = new List<double>();
                foreach (PdfCore.PdfLayoutAnchorRectangle anchor in page.Anchors) {
                    if (anchor.Anchor == RevisionAnchor || anchor.Anchor.StartsWith(RevisionAnchor + ";", StringComparison.Ordinal))
                        lines.Add((anchor.Top, anchor.Bottom));
                    else plain.Add((anchor.Top + anchor.Bottom) / 2D);
                }
                if (lines.Count == 0) return false;
                lines.Sort((first, second) => first.Top.CompareTo(second.Top));
                double x = left + scale * (page.MarginLeft / 2D);
                double barTop = lines[0].Top;
                double barBottom = lines[0].Bottom;
                for (int index = 1; index <= lines.Count; index++) {
                    // Revised lines join into one bar, across blank lines and spacing, until unrevised text comes between.
                    if (index < lines.Count) {
                        double nextTop = lines[index].Top;
                        if (nextTop <= barBottom + 2D || !plain.Any(center => center > barBottom && center < nextTop)) {
                            barBottom = Math.Max(barBottom, lines[index].Bottom);
                            continue;
                        }
                    }
                    // Text in a floating box can reach past the page edge, and any line box a fraction past it; the bar stops there.
                    barTop = Math.Max(0D, barTop);
                    double height = scale * (Math.Min(barBottom, page.PageHeight) - barTop);
                    if (height > 0D)
                        canvas.Shape(Filled(OfficeShape.Rectangle(scale * ChangeBarWidth, height), OfficeColor.Black),
                            OfficeLength.Points(x), OfficeLength.Points(top + scale * barTop));
                    if (index < lines.Count) {
                        barTop = lines[index].Top;
                        barBottom = lines[index].Bottom;
                    }
                }
                return true;
            }

            // A reply without a mark of its own hangs from the comment it answers.
            private string BalloonAnchorId(string id) => (_borrowedAnchors.TryGetValue(id, out string? parent) ? parent : id) + BalloonAnchorSuffix;

            private NativeComment? FindBalloon(string id) =>
                _comments.TryGetValue(id, out NativeComment? comment) ? comment : _deletedCells.TryGetValue(id, out NativeComment? cell) ? cell : null;

            private bool DrawBalloons(PdfCore.PdfPageCanvas canvas, PdfCore.PdfPageOverlayContext page, double scale, double left, double top) {
                // Each comment's balloon starts level with the line its connector leaves: the last line of its text on this
                // page or, as Word for Windows has it, the line its balloon anchor ends on.
                var anchors = new Dictionary<string, (double Top, double Left, double FirstBottom, double Right, double Bottom)>(StringComparer.Ordinal);
                foreach (PdfCore.PdfLayoutAnchorRectangle rectangle in page.Anchors) {
                    int start = rectangle.Anchor.IndexOf(CommentAnchorPrefix, StringComparison.Ordinal);
                    if (start < 0) continue;
                    foreach (string id in rectangle.Anchor.Substring(start + CommentAnchorPrefix.Length).Split(',')) {
                        if (anchors.TryGetValue(id, out var existing))
                            anchors[id] = (existing.Top, existing.Left, existing.FirstBottom, rectangle.Right, rectangle.Bottom);
                        else anchors[id] = (rectangle.Top, rectangle.Left, rectangle.Bottom, rectangle.Right, rectangle.Bottom);
                    }
                }
                foreach (KeyValuePair<string, string> borrowed in _borrowedAnchors) {
                    if (!anchors.ContainsKey(borrowed.Key) && anchors.TryGetValue(borrowed.Value, out var parentAnchor)) anchors[borrowed.Key] = parentAnchor;
                }
                var balloons = anchors
                    .Select(pair => (Comment: FindBalloon(pair.Key), Anchor: pair.Value))
                    .Where(item => item.Comment?.Runs != null)
                    // A Windows balloon is drawn once, on the page its own anchor is on.
                    .Where(item => !_layout.IsWindows || item.Comment!.IsDeletedCell || anchors.ContainsKey(BalloonAnchorId(item.Comment.Id)))
                    .Select(item => (Comment: item.Comment!, Anchor: anchors.TryGetValue(BalloonAnchorId(item.Comment!.Id), out var own) ? own : item.Anchor))
                    .OrderBy(item => item.Anchor.Bottom).ThenBy(item => item.Comment.Sequence).ToList();
                if (balloons.Count == 0) return false;

                double paneLeft = left + scale * (page.PageWidth - page.MarginRight + _layout.PaneGap);
                double paneTop = top;
                double paneBottom = top + scale * page.PageHeight;
                double balloonLeft = paneLeft + scale * _layout.BalloonInset;
                double balloonWidth = scale * _layout.BalloonWidth;
                double textScale = scale * _layout.BalloonTextScale;
                // Balloons that together are taller than the pane are drawn with smaller text until they fit, so they never overlap.
                double paneHeight = paneBottom - paneTop;
                double fit = 1D;
                List<(NativeComment Comment, double Top, double Height, PdfCore.PdfCanvasTextBoxStyle Style, List<PdfCore.PdfTextRun> Runs)> placed;
                for (int attempt = 0; ; attempt++) {
                    placed = PlaceBalloons(balloons, page, scale, textScale * fit, fit, top, paneTop, balloonWidth);
                    double total = placed.Sum(balloon => balloon.Height) + scale * _layout.BalloonGap * (placed.Count - 1);
                    if (total <= paneHeight || attempt == 8) break;
                    fit *= Math.Max(0.5D, paneHeight / total * 0.98D);
                }
                // Balloons that run past the pane move up, never above it.
                double limit = paneBottom;
                for (int index = placed.Count - 1; index >= 0; index--) {
                    var balloon = placed[index];
                    double balloonTop = Math.Max(paneTop, Math.Min(balloon.Top, limit - balloon.Height));
                    placed[index] = (balloon.Comment, balloonTop, balloon.Height, balloon.Style, balloon.Runs);
                    limit = balloonTop - scale * _layout.BalloonGap;
                }

                double reach = left + scale * (page.PageWidth - page.MarginRight + ConnectorReach);
                for (int index = 0; index < placed.Count; index++) {
                    var balloon = placed[index];
                    var anchor = anchors[balloon.Comment.Id];
                    OfficeColor color = balloon.Comment.Resolved ? Tint(AuthorColorOf(balloon.Comment)) : AuthorColorOf(balloon.Comment);
                    double startX = left + scale * anchor.Left;
                    // A comment without text before its mark points at the start of the text that follows it.
                    double endX = left + scale * (_leadingPoints.Contains(balloon.Comment.Id) ? anchor.Left : anchor.Right);
                    // The connector leaves from the balloon's own anchor, which can sit above the end of the commented text.
                    if (!anchors.TryGetValue(BalloonAnchorId(balloon.Comment.Id), out var leave)) leave = anchor;
                    double leaveX = left + scale * (_leadingPoints.Contains(balloon.Comment.Id) ? leave.Left : leave.Right);
                    double leaveY = top + scale * leave.Bottom;
                    double lineTop = top + scale * anchor.Top;
                    double firstBottom = top + scale * anchor.FirstBottom;
                    double lineBottom = top + scale * anchor.Bottom;
                    if (!_borrowedAnchors.ContainsKey(balloon.Comment.Id)) {
                        if (!_points.Contains(balloon.Comment.Id)) Bracket(canvas, startX, lineTop, firstBottom, color, scale);
                        Bracket(canvas, endX, lineBottom - (firstBottom - lineTop), lineBottom, color, scale);
                        Connector(canvas, leaveX, leaveY, reach, leaveY, color, scale);
                        Connector(canvas, reach, leaveY, balloonLeft, balloon.Top + scale * ConnectorBalloonDrop, color, scale);
                    }
                    canvas.TextBox(balloon.Runs, OfficeLength.Points(balloonLeft), OfficeLength.Points(balloon.Top),
                        OfficeLength.Points(balloonWidth), OfficeLength.Points(balloon.Height), balloon.Style);
                }
                return true;
            }

            private List<(NativeComment Comment, double Top, double Height, PdfCore.PdfCanvasTextBoxStyle Style, List<PdfCore.PdfTextRun> Runs)> PlaceBalloons(
                List<(NativeComment Comment, (double Top, double Left, double FirstBottom, double Right, double Bottom) Anchor)> balloons,
                PdfCore.PdfPageOverlayContext page, double scale, double textScale, double fit, double top, double paneTop, double balloonWidth) {
                var placed = new List<(NativeComment Comment, double Top, double Height, PdfCore.PdfCanvasTextBoxStyle Style, List<PdfCore.PdfTextRun> Runs)>();
                foreach (var (comment, anchor) in balloons) {
                    OfficeColor author = AuthorColorOf(comment);
                    List<PdfCore.PdfTextRun> runs = comment.Runs!.Select(run => {
                        PdfCore.PdfTextRun scaled = run.WithLayoutAnchor(null).WithScaledFontSize(textScale, comment.FallbackFontSize);
                        if (comment.Resolved) scaled.SetColor(ResolvedTextColor);
                        return scaled;
                    }).ToList();
                    var style = new PdfCore.PdfCanvasTextBoxStyle {
                        // A deleted-cell balloon is white; comment balloons take the reviewer's tint.
                        Background = comment.IsDeletedCell ? OfficeColor.White : comment.Resolved ? ResolvedFill(author) : Tint(author),
                        BorderColor = comment.Resolved ? Tint(author) : author,
                        BorderWidth = OfficeLength.Points(scale * BalloonBorderWidth),
                        CornerRadius = OfficeLength.Points(scale * BalloonCornerRadius),
                        PaddingLeft = OfficeLength.Points(scale * _layout.BalloonPaddingX),
                        PaddingRight = OfficeLength.Points(scale * _layout.BalloonPaddingX),
                        PaddingTop = OfficeLength.Points(scale * fit * _layout.BalloonPaddingY),
                        PaddingBottom = OfficeLength.Points(scale * fit * _layout.BalloonPaddingY),
                        FontSize = OfficeLength.Points(comment.FallbackFontSize.ToPoints() * textScale)
                    };
                    double height = Math.Max(scale * fit * 8D, page.MeasureTextBoxHeight(runs, balloonWidth, style));
                    double desired = top + scale * (anchor.Bottom - (anchor.FirstBottom - anchor.Top));
                    double previousBottom = placed.Count == 0 ? paneTop : placed[placed.Count - 1].Top + placed[placed.Count - 1].Height + scale * _layout.BalloonGap;
                    placed.Add((comment, Math.Max(desired, previousBottom), height, style, runs));
                }
                return placed;
            }

            private static void Bracket(PdfCore.PdfPageCanvas canvas, double x, double top, double bottom, OfficeColor color, double scale) {
                if (bottom - top <= 0.01D) return;
                OfficeShape line = OfficeShape.Line(0D, 0D, 0D, bottom - top);
                line.StrokeColor = color;
                line.StrokeWidth = scale * ConnectorWidth;
                canvas.Shape(line, OfficeLength.Points(x), OfficeLength.Points(top));
            }

            private static void Connector(PdfCore.PdfPageCanvas canvas, double x1, double y1, double x2, double y2, OfficeColor color, double scale) {
                if (Math.Abs(x2 - x1) < 0.01D && Math.Abs(y2 - y1) < 0.01D) return;
                OfficeShape line = OfficeShape.Line(x1, y1, x2, y2);
                line.StrokeColor = color;
                line.StrokeWidth = scale * ConnectorWidth;
                line.StrokeDashStyle = OfficeStrokeDashStyle.Dot;
                canvas.Shape(line, OfficeLength.Points(Math.Min(x1, x2)), OfficeLength.Points(Math.Min(y1, y2)));
            }

            private static OfficeShape Filled(OfficeShape shape, OfficeColor color) {
                shape.FillColor = color;
                shape.StrokeColor = null;
                shape.StrokeWidth = 0D;
                return shape;
            }

            // Word fills balloons and commented text with the reviewer's colour at a fixed high lightness.
            private static OfficeColor Tint(OfficeColor color) => WithLightness(color, 0.917D);

            private static OfficeColor ResolvedFill(OfficeColor color) => WithLightness(color, 0.975D);

            private static OfficeColor WithLightness(OfficeColor color, double lightness) {
                double r = color.R / 255D, g = color.G / 255D, b = color.B / 255D;
                double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b));
                double l = (max + min) / 2D;
                double delta = max - min;
                double saturation = delta < 1e-9 ? 0D : delta / (1D - Math.Abs(2D * l - 1D));
                double hue = 0D;
                if (delta >= 1e-9) {
                    if (max == r) hue = ((g - b) / delta % 6D + 6D) % 6D;
                    else if (max == g) hue = (b - r) / delta + 2D;
                    else hue = (r - g) / delta + 4D;
                }
                double chroma = (1D - Math.Abs(2D * lightness - 1D)) * Math.Min(1D, saturation);
                double x = chroma * (1D - Math.Abs(hue % 2D - 1D));
                double m = lightness - chroma / 2D;
                (double R, double G, double B) rgb = hue switch {
                    < 1D => (chroma, x, 0D),
                    < 2D => (x, chroma, 0D),
                    < 3D => (0D, chroma, x),
                    < 4D => (0D, x, chroma),
                    < 5D => (x, 0D, chroma),
                    _ => (chroma, 0D, x)
                };
                return OfficeColor.FromRgb(ToByte(rgb.R + m), ToByte(rgb.G + m), ToByte(rgb.B + m));
            }

            private static byte ToByte(double value) => (byte)Math.Round(Math.Max(0D, Math.Min(1D, value)) * 255D);

            private sealed class NativeComment {
                internal NativeComment(string id, WordComment source, int order) {
                    Id = id;
                    _source = source;
                    Author = source.Author;
                    Order = order;
                }

                // A deleted table cell's balloon: no comment behind it, only the author of the deletion.
                internal NativeComment(string id, string? author, int order) {
                    Id = id;
                    Author = author;
                    Order = order;
                }

                private readonly WordComment? _source;

                internal string Id { get; }
                internal WordComment Source => _source ?? throw new InvalidOperationException("A deleted-cell balloon has no comment.");
                internal bool IsDeletedCell => _source == null;
                internal string? Author { get; }
                internal int Order { get; }
                internal int Sequence { get; set; }
                internal string Label { get; set; } = string.Empty;
                internal bool Resolved { get; set; }
                internal List<PdfCore.PdfTextRun>? Runs { get; set; }
                internal OfficeLength FallbackFontSize { get; set; } = OfficeLength.Points(10D);
            }
        }
    }
}
