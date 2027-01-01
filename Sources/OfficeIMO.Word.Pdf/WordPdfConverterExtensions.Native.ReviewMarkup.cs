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
        private static PdfCore.PdfTextRun ApplyNativeReviewMarkup(PdfCore.PdfTextRun run, WordParagraph source, NativeResolvedTextStyle style) {
            NativeReviewMarkup? markup = CurrentNativeReviewMarkup;
            OfficeXmlNode node = source.RunNode();
            // Tracked changes are shown as copies of their runs. The markup and the references know the runs of the document.
            bool marked = markup?.GetRevisionSource(node) is { Exists: true };
            NativeNodeSource origin = GetNativeNodeSource(marked ? markup!.GetRevisionSource(node) : node);
            if (markup != null && run.InlineElement == null) run = markup.Apply(run, origin.Node, marked);
            if (CurrentNativeStyleReferences is { } references) run = references.ShowPageNumber(run, origin.Node, style.AllCaps || style.SmallCaps)
                .WithLayoutAnchor(references.AddMarks(run.LayoutAnchor, origin.Node));
            if (!origin.HoldsStart) run = WithoutAnchors(run, NativeReviewMarkup.BalloonStartSuffix);
            return origin.HoldsEnd ? run : WithoutAnchors(run, NativeReviewMarkup.BalloonEndSuffix);

            static PdfCore.PdfTextRun WithoutAnchors(PdfCore.PdfTextRun run, string suffix) => NativeReviewMarkup.HoldsBalloonAnchor(run.LayoutAnchor, suffix)
                ? run.WithLayoutAnchor(NativeReviewMarkup.WithoutBalloonAnchors(run.LayoutAnchor!, suffix, _ => true)) : run;
        }

        /// <summary>
        /// Keeps the anchor of a comment's balloon on the last word of the text that carries it, or on the first word when
        /// the balloon hangs from the start of that text, so text that runs over two pages draws the balloon once.
        /// </summary>
        private static List<PdfCore.PdfTextRun> KeepNativeBalloonAnchorAtItsWord(List<PdfCore.PdfTextRun> runs) {
            KeepNativeBalloonAnchor(runs, NativeReviewMarkup.BalloonEndSuffix);
            KeepNativeBalloonAnchor(runs, NativeReviewMarkup.BalloonStartSuffix);
            return runs;
        }

        private static void KeepNativeBalloonAnchor(List<PdfCore.PdfTextRun> runs, string suffix) {
            bool fromEnd = suffix == NativeReviewMarkup.BalloonEndSuffix;
            HashSet<string>? kept = null;
            for (int index = fromEnd ? runs.Count - 1 : 0; fromEnd ? index >= 0 : index < runs.Count; index += fromEnd ? -1 : 1) {
                PdfCore.PdfTextRun run = runs[index];
                if (!NativeReviewMarkup.HoldsBalloonAnchor(run.LayoutAnchor, suffix) || string.IsNullOrWhiteSpace(run.Text)) continue;
                string text = run.Text;
                // The pieces of one source run repeat its anchors; each anchor stays on the first piece that has it.
                kept ??= new HashSet<string>(StringComparer.Ordinal);
                PdfCore.PdfTextRun plain = run.WithLayoutAnchor(NativeReviewMarkup.WithoutBalloonAnchors(run.LayoutAnchor!, suffix, _ => true));
                run = runs[index] = run.WithLayoutAnchor(NativeReviewMarkup.WithoutBalloonAnchors(run.LayoutAnchor!, suffix, id => !kept.Add(id)));
                if (run.LayoutAnchor == plain.LayoutAnchor) continue;
                int split = fromEnd ? text.TrimEnd().LastIndexOf(' ') + 1 : text.IndexOf(' ', text.Length - text.TrimStart().Length);
                if (split <= 0) continue;
                runs[index] = (fromEnd ? plain : run).WithText(text.Substring(0, split));
                runs.Insert(index + 1, (fromEnd ? run : plain).WithText(text.Substring(split)));
                if (!fromEnd) index++;
            }
        }

        /// <summary>Puts the anchors of the comments that hang from an empty paragraph on its mark.</summary>
        private static PdfCore.PdfTextRun ApplyNativeReviewMarkup(PdfCore.PdfTextRun mark, OfficeXmlNode paragraph) =>
            GetNativeMarkAnchor(paragraph) is { } anchor ? mark.WithLayoutAnchor(anchor) : mark;

        /// <summary>The revision colour Word gives <paramref name="revision"/>'s author.</summary>
        private static string GetNativeRevisionColor(OfficeXmlNode revision) =>
            IsNativeMove(revision) ? NativeReviewMarkup.MoveColor : CurrentNativeReviewMarkup?.GetAuthorColor(revision.WAttr("author")) ?? NativeReviewMarkup.AuthorPalette[0];

        /// <summary>The colour of numbers that changed because the list around them did. Word gives them one as it does a reviewer.</summary>
        private static string GetNativeRenumberingColor() =>
            CurrentNativeReviewMarkup?.GetAuthorColor(NativeReviewMarkup.RenumberingAuthor) ?? NativeReviewMarkup.AuthorPalette[0];

        /// <summary>Whether a revision moves text. Word marks moves with double lines in a green of their own, whoever made them.</summary>
        private static bool IsNativeMove(OfficeXmlNode revision) => revision.IsW("moveFrom") || revision.IsW("moveTo");

        /// <summary>Remembers that a revision run drawn as markup stands for <paramref name="source"/>.</summary>
        private static void MapNativeRevisionMarkupRun(OfficeXmlNode source, OfficeXmlNode markupRun, bool reuse) =>
            CurrentNativeReviewMarkup?.MapRevisionRun(source, markupRun, reuse);

        /// <summary>Whether a run drawn as markup was deleted or moved away.</summary>
        private static bool IsNativeDeletedRevisionRun(OfficeXmlNode markupRun) =>
            CurrentNativeReviewMarkup?.GetRevisionSource(markupRun) is { Exists: true } source &&
            source.Ancestors().TakeWhile(ancestor => !ancestor.IsW("p")).Any(ancestor => ancestor.IsW("del") || ancestor.IsW("moveFrom"));

        /// <summary>Installs the page overlay when the view draws change bars or the markup pane.</summary>
        private static void ConfigureNativeReviewMarkupOverlay(PdfCore.PdfCreateOptions options) {
            NativeReviewMarkup? markup = CurrentNativeReviewMarkup;
            if (markup == null || !markup.HasMarkup) return;
            options.PageOverlay = markup.CreatePageOverlay;
            options.PageOverlayScale = page => markup.GetPagePlacement(page.PageWidth.ToPoints(), page.PageHeight.ToPoints(), page.MarginRight.ToPoints());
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
            internal const string MoveColor = "2C6234";
            internal const string RenumberingAuthor = " renumbered";
            private const string UnknownAuthorColor = "605E5C";
            // Comment ids are numbers, so a deleted cell's balloon id cannot collide with one.
            private const string DeletedCellPrefix = "cellDel";
            private const string RevisionAnchor = "r";
            // In a run's anchor list: the line of its first or last word has a change bar.
            private const string RevisedLine = "line";
            internal const string CommentAnchorPrefix = "c=";
            // Mark the one run whose end, or start, a comment's balloon hangs from.
            internal const string BalloonEndSuffix = "!";
            internal const string BalloonStartSuffix = "^";

            internal static bool HoldsBalloonAnchor(string? anchor, string suffix) =>
                anchor != null && anchor.IndexOf(CommentAnchorPrefix, StringComparison.Ordinal) is >= 0 and int start && anchor.IndexOf(suffix, start, StringComparison.Ordinal) >= 0;

            internal static string WithoutBalloonAnchors(string anchor, string suffix, Func<string, bool> remove) {
                int start = anchor.IndexOf(CommentAnchorPrefix, StringComparison.Ordinal) + CommentAnchorPrefix.Length;
                return anchor.Substring(0, start) + string.Join(",", anchor.Substring(start).Split(',').Where(id => !id.EndsWith(suffix, StringComparison.Ordinal) || !remove(id)));
            }

            // Balloon and connector details both Words draw alike; NativeMarkupPaneLayout has the rest.
            private const double BalloonCornerRadius = 4D;
            private const double BalloonBorderWidth = 0.48D;
            private const double ConnectorReach = 4.4D;
            private const double ConnectorBalloonDrop = 6D;
            private const double ChangeBarWidth = 0.72D;
            // A tenth of an inch: one change bar covers lines closer than this.
            private const double ChangeBarReach = 7.2D;
            private static readonly OfficeColor PaneColor = OfficeColor.FromRgb(0xF2, 0xF2, 0xF2);
            private static readonly OfficeColor ResolvedTextColor = OfficeColor.FromRgb(0xBF, 0xBF, 0xBF);

            private readonly WordDocument _document;
            private readonly WordPdfMarkupView _view;
            private readonly NativeMarkupPaneLayout _layout;
            private readonly string _labelFont;
            private readonly double _balloonFontSize;
            private readonly Dictionary<string, int> _authors = new(StringComparer.Ordinal);
            private readonly Dictionary<OfficeXmlNode, string> _runAnchors = new();
            private readonly Dictionary<OfficeXmlNode, string> _highlightedRuns = new();
            private readonly Dictionary<OfficeXmlNode, string> _markAnchors = new();
            private int _order;
            private readonly List<int> _hiddenThreads = new();
            private readonly HashSet<string> _points = new(StringComparer.Ordinal);
            private readonly Dictionary<string, string> _borrowedAnchors = new(StringComparer.Ordinal);
            private readonly Dictionary<string, string> _parentIds = new(StringComparer.Ordinal);
            private readonly Dictionary<OfficeXmlNode, OfficeXmlNode> _revisionRuns = new();
            private readonly Dictionary<OfficeXmlNode, OfficeXmlNode> _markupRuns = new();
            private readonly Dictionary<string, NativeComment> _comments = new(StringComparer.Ordinal);
            private readonly Dictionary<string, NativeComment> _deletedCells = new(StringComparer.Ordinal);
            private readonly Dictionary<OfficeXmlNode, string> _revisedLines = new();
            private readonly HashSet<OfficeXmlNode> _revisedMarks = new();
            // While the document is scanned: the runs of each paragraph that draw something outside field codes.
            private readonly Dictionary<OfficeXmlNode, HashSet<OfficeXmlNode>> _fieldVisibleRuns = new();
            // The cells and text boxes that hold changed lines.
            private readonly Dictionary<OfficeXmlNode, int> _columns = new();
            private readonly Dictionary<OfficeXmlNode, bool> _formattedTables = new();
            private readonly bool _facingPages;
            private bool _hasRevisions;

            internal NativeReviewMarkup(WordDocument document, WordPdfMarkupView view, WordPdfWordEdition layout) {
                _document = document;
                _view = view;
                _layout = NativeMarkupPaneLayout.For(layout);
                (_labelFont, _balloonFontSize) = GetNativeBalloonTextStyle(document, _layout.BalloonFont);
                _facingPages = new[] { "mirrorMargins", "evenAndOddHeaders" }.Any(setting => document.SettingsNode().WChild(setting).OnOff() == true);
                Scan(document);
                _fieldVisibleRuns.Clear();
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
            internal string? BalloonLabelFont => ShowsPane ? _labelFont : null;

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

            /// <summary>The run in the document whose marked copy this is, or none.</summary>
            internal OfficeXmlNode GetRevisionSource(OfficeXmlNode markupRun) =>
                _revisionRuns.TryGetValue(markupRun, out OfficeXmlNode source) ? source : default;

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
                    foreach (OfficeXmlNode paragraph in root.DescendantElements().Where(element => element.IsW("p")))
                        MarkRevisedLines(document, paragraph);
                }
                // Comments are drawn for the body; comments in other stories stay reported as omitted.
                OfficeXmlNode body = document.BodyNode();
                if (body.IsNone) return;
                bool pane = _view == WordPdfMarkupView.AllMarkup;
                Dictionary<string, WordComment> commentsById = pane
                    ? document.Comments.Where(comment => comment.Id != null).GroupBy(comment => comment.Id!, StringComparer.Ordinal)
                        .ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal)
                    : new Dictionary<string, WordComment>(StringComparer.Ordinal);
                // Word shows no comment that has no mark in the text, even when its range is there.
                var marked = new HashSet<string>(body.DescendantElements().Where(element => element.IsW("commentReference")).Select(element => element.WAttr("id")).OfType<string>(), StringComparer.Ordinal);
                bool IsShown(string id) => marked.Contains(id) && commentsById.ContainsKey(id);
                var hidden = new HashSet<string>(StringComparer.Ordinal);
                if (!_layout.IsWindows)
                    foreach (string id in FindCommentsWithoutBalloon(body))
                        if (commentsById.TryGetValue(id, out WordComment? crossing) && commentsById.Remove(id) && crossing.ParentParaId == null) hidden.Add(id);
                var open = new List<string>();
                var covered = new HashSet<string>(StringComparer.Ordinal);
                var places = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
                foreach (OfficeXmlNode element in body.DescendantElements()) {
                    if (element.NamespaceId != WordXml.W) continue;
                    switch (element.LocalName) {
                        case "commentRangeStart":
                            if (element.WAttr("id") is string startId && IsShown(startId)) {
                                Register(startId, commentsById);
                                if (!places.ContainsKey(startId)) places[startId] = element;
                                if (!open.Contains(startId)) open.Add(startId);
                            }
                            break;
                        case "commentRangeEnd":
                            if (element.WAttr("id") is string endId && open.Remove(endId) && !IsBehindTable(element)) places[endId] = element;
                            break;
                        case "commentReference":
                            if (element.WAttr("id") is string referenceId && commentsById.ContainsKey(referenceId)) {
                                Register(referenceId, commentsById);
                                // Word numbers comments in the order of their marks, not of the text they cover.
                                _comments[referenceId].Order = _order++;
                                // A comment without commented text is anchored where its mark sits.
                                if (!covered.Contains(referenceId)) _points.Add(referenceId);
                                if (open.Remove(referenceId) || !covered.Contains(referenceId)) places[referenceId] = element;
                            } else if (element.WAttr("id") is string hiddenId && hidden.Remove(hiddenId)) _hiddenThreads.Add(_order++);
                            break;
                        case "r":
                            if (!HasNativeReviewText(document, element)) break;
                            foreach (string id in open) {
                                AddCommentAnchor(element, id, covered);
                                if (!_highlightedRuns.ContainsKey(element)) _highlightedRuns[element] = id;
                            }
                            break;
                    }
                }
                if (_comments.Count > 0) AddBalloonAnchors(document, body, places, covered);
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
                if (pane) AddDeletedCellBalloons(document, body);
            }

            // Changed text has a change bar beside each of its lines. A paragraph whose mark was inserted, deleted or formatted
            // has one beside its last line, and changed paragraph formatting has one beside the first line.
            private void MarkRevisedLines(WordDocument document, OfficeXmlNode paragraph) {
                OfficeXmlNode properties = paragraph.WChild("pPr");
                bool first = properties.WChild("pPrChange").Exists;
                // The end of a cell can't be inserted or deleted without its row, so its last paragraph keeps the mark.
                OfficeXmlNode block = paragraph;
                static bool EndsStory(OfficeXmlNode item) => !item.ElementsAfter().Any(next => next.IsW("p") || next.IsW("tbl") || next.IsW("sdt") ||
                    next.IsW("customXml") && next.DescendantElements().Any(inner => inner.IsW("p")));
                while ((block.Parent.IsW("sdtContent") || block.Parent.IsW("customXml")) && EndsStory(block))
                    block = block.Parent.IsW("customXml") ? block.Parent : block.Parent.Parent;
                bool endsCell = block.Parent.IsW("tc") && EndsStory(block);
                bool last = properties.WChild("rPr").Elements().Any(change => !endsCell && IsNativeContentRevision(change) || change.IsW("rPrChange"));
                last |= MarkRevisedLineEndSpaces(document, paragraph);
                if (!first && !last) {
                    _hasRevisions |= IsInRevisedRow(paragraph) || paragraph.DescendantElements().Any(change => change.IsW("rPrChange"));
                    return;
                }
                _hasRevisions = true;
                List<OfficeXmlNode> runs = paragraph.DescendantElements()
                    .Where(run => run.IsW("r") && (PaintsText(document, run) || PaintsInlinePicture(document, run)) && run.Ancestor(WordXml.W, "p") == paragraph).ToList();
                // The mark stands for a line without text: the only one, or the one behind a line break at the end.
                bool markLine = runs.Count == 0 || last && EndsWithLineBreak(document, paragraph);
                if (markLine) _revisedMarks.Add(paragraph);
                if (runs.Count == 0) return;
                if (first) MarkRevisedLine(runs[0], BalloonStartSuffix);
                if (last && !markLine) MarkRevisedLine(runs[runs.Count - 1], BalloonEndSuffix);
            }

            private void MarkRevisedLine(OfficeXmlNode run, string suffix) =>
                _revisedLines[run] = (_revisedLines.TryGetValue(run, out string? existing) ? existing + "," : string.Empty) + RevisedLine + GetColumn(run) + suffix;

            // The table cell, text box or framed paragraph whose lines a node belongs to; the lines of a story itself are column 0.
            private string GetColumn(OfficeXmlNode node) {
                OfficeXmlNode holder = node.Ancestors().Prepend(node).FirstOrDefault(ancestor => ancestor.IsW("tc") || ancestor.IsW("txbxContent") ||
                    ancestor.IsW("p") && ResolveNativeParagraphFrame(_document.ParagraphView(ancestor)).Exists);
                if (holder.IsNone) return "0";
                if (!_columns.TryGetValue(holder, out int column)) _columns[holder] = column = _columns.Count + 1;
                return column.ToString(CultureInfo.InvariantCulture);
            }

            // Spaces at the end of a line and hidden text take no place in it, but a change of them still marks the line: at
            // its last text, at the break that ends a line without text, or, as the result tells, with the last line.
            private bool MarkRevisedLineEndSpaces(WordDocument document, OfficeXmlNode paragraph) {
                bool changed = false;
                if (!IsInRevisedRow(paragraph) && !paragraph.DescendantElements().Any(element => element.IsTrackedChangeContainer())) return changed;
                OfficeXmlNode text = default;
                foreach (OfficeXmlNode run in paragraph.DescendantElements().Where(run => run.IsW("r") && run.Ancestor(WordXml.W, "p") == paragraph)) {
                    if (!HasNativeFieldVisibleRunContent(run)) continue;
                    bool hidden = IsNativeHiddenRunContent(document, run), paints = PaintsText(document, run) || PaintsInlinePicture(document, run);
                    foreach (OfficeXmlNode child in run.Elements()) {
                        if (hidden && !child.IsW("t") && !child.IsW("delText")) continue;
                        if (child.IsW("br") || child.IsW("cr")) {
                            if (changed) MarkRevisedLine(text.Exists ? text : run, text.Exists ? BalloonEndSuffix : BalloonStartSuffix);
                            changed = false;
                            text = default;
                        } else if ((child.IsW("t") || child.IsW("delText")) && (hidden || string.IsNullOrWhiteSpace(child.InnerText))) {
                            changed |= child.InnerText.Length > 0 && IsInRevision(run);
                        } else if (paints && !child.IsW("rPr") && !child.IsW("lastRenderedPageBreak")) {
                            // The layout keeps the change of a space before a word.
                            if (child.IsW("t") || child.IsW("delText")) changed = false;
                            text = run;
                        }
                    }
                }
                return changed;
            }

            // Spaces and tabs behind the last line break leave its line empty.
            private bool EndsWithLineBreak(WordDocument document, OfficeXmlNode paragraph) {
                foreach (OfficeXmlNode element in paragraph.DescendantElements().Reverse()) {
                    bool lineBreak = element.IsW("cr") || element.IsW("br") && element.WAttr("type") is null or "textWrapping";
                    if (!lineBreak && !((element.IsW("t") || element.IsW("delText") || element.Is(WordXml.M, "t")) && !string.IsNullOrWhiteSpace(element.InnerText)) &&
                        !(element.NamespaceId == WordXml.W && element.LocalName is "br" or "sym" or "ptab" or "drawing" or "pict" or "object" or "ffData" or "footnoteReference" or "endnoteReference")) continue;
                    if (element.Ancestor(WordXml.W, "p") != paragraph || IsNativeHiddenRunContent(document, element)) continue;
                    if (element.Parent.IsW("r") && !HasNativeFieldVisibleRunContent(element.Parent)) continue;
                    return lineBreak;
                }
                return false;
            }

            // A range that ends right behind a table: between it and the next paragraph, or before that paragraph's first run.
            private static bool IsBehindTable(OfficeXmlNode rangeEnd) =>
                PreviousContent(rangeEnd) is var previous && (previous.IsNone && rangeEnd.Parent.IsW("p") ? PreviousContent(rangeEnd.Parent) : previous).IsW("tbl");

            // The sibling before a node, without the marks that take no place in the text.
            private static OfficeXmlNode PreviousContent(OfficeXmlNode node) =>
                node.ElementsBefore().FirstOrDefault(element => element.NamespaceId == WordXml.W &&
                    element.LocalName is not ("pPr" or "commentRangeStart" or "commentRangeEnd" or "bookmarkStart" or "bookmarkEnd" or "proofErr"));

            // Word hangs a comment's balloon from the end of its range, or from the start of a range that ends right behind a
            // table. For Windows, a range that ends where its paragraph starts ends with the paragraph before it. Only a run that paints
            // text has a place on the page: the text before the range end holds the balloon, else the text behind it, else
            // the paragraph's own mark.
            private void AddBalloonAnchors(WordDocument document, OfficeXmlNode body, Dictionary<string, OfficeXmlNode> places, HashSet<string> covered) {
                var holders = new Dictionary<OfficeXmlNode, List<string>>();
                foreach (KeyValuePair<string, OfficeXmlNode> place in places) {
                    if (!holders.TryGetValue(place.Value, out List<string>? ids)) holders[place.Value] = ids = new List<string>();
                    ids.Add(place.Key);
                }
                var waiting = new List<string>();
                OfficeXmlNode paragraph = default, previous = default, last = default;
                // The paragraphs around the text box the walk is in, as they were when it entered.
                var around = new Stack<(OfficeXmlNode Paragraph, OfficeXmlNode Previous, bool Started, List<string> Waiting)>();
                bool started = false;
                void Hang(OfficeXmlNode run, string id, string suffix) {
                    AddCommentAnchor(run, id, covered);
                    _runAnchors[run] += "," + id + suffix;
                }
                bool HangBehind(OfficeXmlNode text, OfficeXmlNode holder, string id) {
                    if (text.Exists) Hang(text, id, BalloonEndSuffix);
                    else if (holder.Exists && IsBlankParagraph(document, holder)) {
                        covered.Add(id);
                        _markAnchors[holder] = (_markAnchors.TryGetValue(holder, out string? existing) ? existing + "," : CommentAnchorPrefix) + id + "," + id + BalloonEndSuffix;
                    } else return false;
                    return true;
                }
                void Close(OfficeXmlNode next) {
                    waiting.RemoveAll(id => HangBehind(previous, paragraph, id));
                    paragraph = next;
                    previous = default;
                    started = false;
                }
                // Goes on with the paragraph an element is in, behind the text boxes that end before it.
                void Return(OfficeXmlNode owner) {
                    while (paragraph != owner && around.Count > 0) {
                        Close(default);
                        List<string> unplaced = waiting;
                        (paragraph, previous, started, waiting) = around.Pop();
                        waiting.AddRange(unplaced);
                    }
                }
                foreach (OfficeXmlNode element in body.DescendantElements()) {
                    bool held = holders.TryGetValue(element, out List<string>? ids);
                    if (!held && !element.IsW("p") && !element.IsW("r")) continue;
                    OfficeXmlNode owner = element.Ancestor(WordXml.W, "p");
                    Return(owner);
                    if (element.IsW("p") && owner.Exists) {
                        around.Push((paragraph, previous, started, waiting));
                        (paragraph, previous, started, waiting) = (element, default, false, new List<string>());
                    } else if (element.IsW("p")) Close(element);
                    else if (element.IsW("r") && PaintsText(document, element)) {
                        foreach (string id in waiting) Hang(element, id, BalloonStartSuffix);
                        waiting.Clear();
                        previous = last = element;
                    }
                    if (element.IsW("r") && !started)
                        started = element.Elements().Any(child => !child.IsW("rPr") && !child.IsW("commentReference") && !child.IsW("lastRenderedPageBreak"));
                    if (!held) continue;
                    if (owner != paragraph) Close(owner);
                    OfficeXmlNode before = !_layout.IsWindows || started || element.IsW("commentRangeStart") || !paragraph.Exists ? default : PreviousContent(paragraph);
                    if (!before.IsW("p")) before = default;
                    OfficeXmlNode end = before.IsNone ? previous : before.DescendantElements().LastOrDefault(run => run.IsW("r") && PaintsText(document, run) && run.Ancestor(WordXml.W, "p") == before);
                    foreach (string id in ids!)
                        if (element.IsW("commentRangeStart") || !HangBehind(end, before, id)) waiting.Add(id);
                }
                Return(default);
                Close(default);
                if (last.Exists) foreach (string id in waiting) Hang(last, id, BalloonEndSuffix);
            }

            // An empty line: its paragraph mark is all that has a place on the page.
            private static bool IsBlankParagraph(WordDocument document, OfficeXmlNode paragraph) =>
                !IsSectionMarkOnly(paragraph) && ShouldRenderNativeEmptyParagraphLineBox(document.ParagraphView(paragraph)) &&
                paragraph.DescendantElements().Where(element => element.IsW("r")).All(run => run.Elements().All(child => (
                    child.IsW("rPr") || child.IsW("commentReference") || child.IsW("lastRenderedPageBreak") || child.IsW("t") && string.IsNullOrWhiteSpace(child.InnerText) ||
                    // A page break alone in its paragraph stands on a line of its own.
                    child.IsW("br") && child.WAttr("type") == "page" && UsesModernNativeWordLayout(document))));

            internal bool HangsBalloonFromMark(OfficeXmlNode paragraph) => ShowsPane && _markAnchors.ContainsKey(paragraph);

            internal string? GetMarkAnchor(OfficeXmlNode paragraph) =>
                CreateAnchor(_revisedMarks.Contains(paragraph) || IsInRevisedRow(paragraph) ? paragraph : default, ShowsPane && _markAnchors.TryGetValue(paragraph, out string? anchor) ? anchor : null);

            // Pictures beside equations and in picture content controls are not drawn in their line.
            private readonly Dictionary<OfficeXmlNode, bool> _paragraphEquations = new();

            private bool ContainsEquation(WordDocument document, OfficeXmlNode paragraph) {
                if (!_paragraphEquations.TryGetValue(paragraph, out bool found)) {
                    found = document.EquationOccurrences(paragraph).Count != 0;
                    _paragraphEquations.Add(paragraph, found);
                }
                return found;
            }

            private bool PaintsInlinePicture(WordDocument document, OfficeXmlNode run) =>
                run.Elements().Any(child => child.IsW("drawing") && GetNativeInlinePictureFrame(child).Exists ||
                    (child.IsW("pict") || child.IsW("object")) && child.Elements().Any(IsNativeInlineVmlPicture)) &&
                !IsNativeHiddenRunContent(document, run) && HasNativeFieldVisibleRunContent(run) &&
                !ContainsEquation(document, run.Ancestor(WordXml.W, "p")) &&
                !run.Ancestors().Any(ancestor => ancestor.IsRunContentControl() && IsNativePictureControl(ancestor));

            private bool PaintsText(WordDocument document, OfficeXmlNode run) =>
                (run.WChild("tab").Exists || run.WChild("sym").Exists || DrawsFormField(document, run) ||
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
                        .FirstOrDefault(element => element.IsW("r") && HasNativeReviewText(document, element) && element.Ancestor(WordXml.W, "tc") == cell &&
                            !IsNativeHiddenRunContent(document, element) && HasNativeFieldVisibleRunContent(element));
                    if (!run.Exists) continue;
                    string id = DeletedCellPrefix + _deletedCells.Count.ToString(CultureInfo.InvariantCulture);
                    string? author = deleted.WAttr("author");
                    GetAuthorColor(author);
                    _deletedCells[id] = new NativeComment(id, author, _deletedCells.Count);
                    AddCommentAnchor(run, id, covered);
                }
            }

            // Markup draws deleted text, so a deleted run still anchors the balloon.
            private bool HasNativeFieldVisibleRunContent(OfficeXmlNode run) {
                OfficeXmlNode paragraph = run.Ancestor(WordXml.W, "p");
                // The guide text of a ruby is not drawn.
                if (paragraph.IsNone || run.Ancestor(WordXml.W, "rt").Exists) return false;
                if (!_fieldVisibleRuns.TryGetValue(paragraph, out HashSet<OfficeXmlNode>? visible))
                    _fieldVisibleRuns.Add(paragraph, visible = WordComplexFieldRunVisibility.GetVisibleReviewRuns(paragraph));
                return visible.Contains(run);
            }

            // Word for Mac draws no balloon for a comment whose range crosses a table boundary: it starts in a table and ends
            // outside it, ends in a different table, or encloses a table. The same goes for a range that takes in the end of
            // a paragraph and stops before anything in a later one, or between paragraphs. The comment stays in the document,
            // but its balloon, highlight and connector are left out of the export, and a document whose comments are all like
            // this gets no markup pane for them. Only a complete range counts: a start whose mark comes before any end
            // is a point comment, closed at its mark as the comment scan does.
            private static IEnumerable<string> FindCommentsWithoutBalloon(OfficeXmlNode body) {
                var starts = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
                var open = new HashSet<string>(StringComparer.Ordinal);
                var enclosing = new HashSet<string>(StringComparer.Ordinal);
                var hidden = new HashSet<string>(StringComparer.Ordinal);
                // The paragraph a range starts in. One that starts between paragraphs starts with the next one.
                var firstParagraphs = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
                var waiting = new List<string>();
                var filled = new HashSet<OfficeXmlNode>();
                foreach (OfficeXmlNode element in body.DescendantElements()) {
                    if (element.NamespaceId != WordXml.W) continue;
                    switch (element.LocalName) {
                        case "tbl":
                            enclosing.UnionWith(open);
                            break;
                        case "p":
                            foreach (string id in waiting) firstParagraphs[id] = element;
                            waiting.Clear();
                            break;
                        case "t" or "delText" or "tab" or "ptab" or "br" or "sym" or "drawing" or "pict" or "object" or "footnoteReference" or "endnoteReference"
                            when element.Parent.IsW("r") && (element.LocalName is not ("t" or "delText") || element.InnerText.Length > 0):
                            filled.Add(element.Ancestor(WordXml.W, "p"));
                            break;
                        case "commentReference":
                            if (element.WAttr("id") is string referenceId) open.Remove(referenceId);
                            break;
                        case "commentRangeStart":
                            if (element.WAttr("id") is string startId && !starts.ContainsKey(startId)) {
                                starts[startId] = element.Ancestor(WordXml.W, "tbl");
                                open.Add(startId);
                                OfficeXmlNode paragraph = element.Ancestor(WordXml.W, "p");
                                if (paragraph.Exists) firstParagraphs[startId] = paragraph;
                                else waiting.Add(startId);
                            }
                            break;
                        case "commentRangeEnd":
                            if (element.WAttr("id") is string endId && starts.TryGetValue(endId, out OfficeXmlNode startTable) && open.Remove(endId) &&
                                (enclosing.Contains(endId) || startTable != element.Ancestor(WordXml.W, "tbl") || StopsBeforeParagraph(endId, element.Ancestor(WordXml.W, "p")))) {
                                hidden.Add(endId);
                            }
                            break;
                    }
                }
                return hidden;

                bool StopsBeforeParagraph(string id, OfficeXmlNode last) =>
                    firstParagraphs.TryGetValue(id, out OfficeXmlNode first) && first != last && (last.IsNone || !filled.Contains(last));
            }

            /// <summary>
            /// The number of body comments, replies included, that no markup view can show because their range, or the
            /// range of the comment they answer, crosses a table boundary or stops before a later paragraph. Comments the All Markup pane can draw are not
            /// counted in any view, so a reply with its own range under a crossing comment stays out of the subtotal.
            /// </summary>
            internal static int CountCommentsWithoutBalloon(WordDocument document, NativeReviewMarkup? markup, WordPdfWordEdition layout) {
                OfficeXmlNode body = document.BodyNode();
                if (body.IsNone || NativeMarkupPaneLayout.For(layout).IsWindows) return 0;
                var crossing = new HashSet<string>(FindCommentsWithoutBalloon(body), StringComparer.Ordinal);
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

            private static bool HasNativeReviewText(WordDocument document, OfficeXmlNode run) =>
                run.WElements("t").Any(text => text.InnerText.Length > 0) || run.WElements("delText").Any(text => text.InnerText.Length > 0) ||
                run.WChild("tab").Exists || run.WChild("sym").Exists || DrawsFormField(document, run);

            // A legacy check box or drop-down field without a result is drawn from the run that begins it.
            private static bool DrawsFormField(WordDocument document, OfficeXmlNode run) =>
                run.WElements("fldChar").Any(field => GetNativeLegacyFormFieldText(field) != null);

            private void Register(string id, Dictionary<string, WordComment> commentsById) {
                if (_comments.ContainsKey(id)) return;
                WordComment comment = commentsById[id];
                _comments[id] = new NativeComment(id, comment, _order++);
                GetAuthorColor(comment.Author);
            }

            private void AddCommentAnchor(OfficeXmlNode run, string id, HashSet<string> covered) {
                covered.Add(id);
                _runAnchors.TryGetValue(run, out string? existing);
                var ids = existing == null ? new List<string>() : existing.Substring(CommentAnchorPrefix.Length).Split(',').ToList();
                if (!ids.Contains(id)) ids.Add(id);
                _runAnchors[run] = CommentAnchorPrefix + string.Join(",", ids);
            }

            // Word numbers threads in text order. Word for Windows counts every comment, each thread's replies straight after
            // the comment that starts it; Word for Mac counts the threads, also one it draws no balloon for, and the
            // comments within each.
            private void NumberComments() {
                var roots = new Dictionary<NativeComment, NativeComment>();
                foreach (NativeComment comment in _comments.Values) {
                    NativeComment root = comment;
                    var visited = new HashSet<string>(StringComparer.Ordinal) { comment.Id };
                    while (_parentIds.TryGetValue(root.Id, out string? parentId) && _comments.TryGetValue(parentId, out NativeComment? parent) && visited.Add(parentId))
                        root = parent;
                    if (root != comment) roots[comment] = root;
                }
                int count = 0;
                int threads = 0;
                foreach (NativeComment root in _comments.Values.Where(comment => !roots.ContainsKey(comment)).OrderBy(comment => comment.Order)) {
                    threads++;
                    string thread = (_layout.IsWindows ? count + 1 : threads + _hiddenThreads.Count(order => order < root.Order)).ToString(CultureInfo.InvariantCulture);
                    int position = 0;
                    foreach (NativeComment comment in new[] { root }.Concat(roots.Where(pair => pair.Value == root).Select(pair => pair.Key).OrderBy(reply => reply.Order))) {
                        comment.Sequence = ++count;
                        position++;
                        comment.Label = (comment.Source.Initials ?? string.Empty) + (comment == root
                            ? thread
                            : _layout.IsWindows
                                ? count.ToString(CultureInfo.InvariantCulture) + "R" + thread
                                : thread + "R" + position.ToString(CultureInfo.InvariantCulture));
                        comment.Resolved = (root.Source.IsResolved ?? comment.Source.IsResolved) == true;
                    }
                }
            }

            /// <summary>Anchors the text of a run of the document, which can be drawn as a marked copy of it.</summary>
            internal PdfCore.PdfTextRun Apply(PdfCore.PdfTextRun run, OfficeXmlNode source, bool marked) {
                bool revision = marked || IsInRevision(source) || source.WChild("rPr").WChild("rPrChange").Exists;
                string? comments = ShowsPane && _runAnchors.TryGetValue(source, out string? anchor) ? anchor : null;
                if (!revision && _revisedLines.TryGetValue(source, out string? line)) comments = comments == null ? CommentAnchorPrefix + line : comments + "," + line;
                if (CreateAnchor(revision ? source.Ancestor(WordXml.W, "p") : default, comments) is not { } key) return run;
                PdfCore.PdfTextRun anchored = run.WithLayoutAnchor(key);
                // Only commented text is tinted; a comment without a range just anchors at its mark.
                if (comments != null && anchored.BackgroundColor == null && _highlightedRuns.TryGetValue(source, out string? highlightId) &&
                    _comments.TryGetValue(highlightId, out NativeComment? first)) {
                    anchored.SetBackgroundColor(first.Resolved ? ResolvedFill(AuthorColorOf(first)) : Tint(AuthorColorOf(first)));
                }
                return anchored;
            }

            /// <summary>Anchors a drawing of changed content, such as an equation, whose line gets a change bar.</summary>
            internal string GetRevisedLineAnchor(OfficeXmlNode content) => RevisionAnchor + GetColumn(content);

            private string? CreateAnchor(OfficeXmlNode revised, string? comments) {
                if (!revised.Exists) return comments;
                string anchor = GetRevisedLineAnchor(revised);
                return comments == null ? anchor : anchor + ";" + comments;
            }

            private static bool TryGetRevisedLineColumn(string anchor, out string column) {
                bool revised = anchor.StartsWith(RevisionAnchor, StringComparison.Ordinal);
                int start = revised ? RevisionAnchor.Length : anchor.IndexOf(RevisedLine, StringComparison.Ordinal) + RevisedLine.Length;
                column = string.Empty;
                if (!revised && start < RevisedLine.Length) return false;
                int end = start;
                while (end < anchor.Length && char.IsDigit(anchor[end])) end++;
                column = anchor.Substring(start, end - start);
                return true;
            }

            internal bool IsInRevision(OfficeXmlNode run) {
                for (OfficeXmlNode ancestor = run.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                    if (ancestor.IsW("p")) return IsInRevisedRow(ancestor);
                    if (ancestor.IsTrackedChangeContainer()) return true;
                }
                return false;
            }

            // Every line of an inserted or deleted table row has a change bar, and every line of a table with changed formatting:
            // its own, that of its columns or that of any of its rows or cells.
            private bool IsInRevisedRow(OfficeXmlNode paragraph) {
                OfficeXmlNode story = paragraph.Parent;
                while (story.IsW("sdtContent")) story = story.Parent.Parent;
                if (!story.IsW("tc")) return false;
                if (paragraph.Ancestor(WordXml.W, "tr").WChild("trPr").Elements().Any(change => change.IsW("ins") || change.IsW("del"))) return true;
                OfficeXmlNode table = paragraph.Ancestor(WordXml.W, "tbl");
                if (!_formattedTables.TryGetValue(table, out bool formatted)) _formattedTables[table] = formatted = HasFormattingRevision(table);
                return formatted;
            }

            private static bool HasFormattingRevision(OfficeXmlNode table) =>
                table.WChild("tblPr").WChild("tblPrChange").Exists || table.WChild("tblGrid").WChild("tblGridChange").Exists ||
                table.LogicalTableRows().Any(row => row.WChild("trPr").WChild("trPrChange").Exists || row.WChild("tblPrEx").WChild("tblPrExChange").Exists ||
                    row.LogicalTableCells().Any(cell => cell.WChild("tcPr").WChild("tcPrChange").Exists));

            private OfficeColor AuthorColorOf(NativeComment comment) => OfficeColor.Parse(GetAuthorColor(comment.Author), OfficeColorSyntax.Hex);

            internal void PrepareBalloons(NativeDocumentDefaults nativeDefaults, NativeFontMap nativeFontMap) {
                if (!ShowsPane) return;
                foreach (NativeComment comment in _comments.Values) {
                    var runs = new List<PdfCore.PdfTextRun>();
                    bool firstParagraph = true;
                    double? lineHeight = null;
                    // Comment paragraphs come back once per run; each paragraph is laid out once.
                    var seen = new HashSet<OfficeXmlNode>();
                    foreach (WordParagraph paragraph in comment.Source.Paragraphs) {
                        if (!seen.Add(paragraph.ParagraphNode)) continue;
                        List<PdfCore.PdfTextRun> paragraphRuns;
                        using (UseNativeReviewMarkup(null)) {
                            paragraphRuns = CreateNativeCellParagraphRuns(paragraph, null, NativeTableStyleDefaults.Empty, nativeDefaults, nativeFontMap);
                        }
                        lineHeight = Math.Min(lineHeight ?? double.PositiveInfinity,
                            ResolveNativeParagraphSingleLineHeight(paragraph, nativeDefaults, GetNativeParagraphStyleDefaults(paragraph), nativeFontMap: nativeFontMap));
                        if (!firstParagraph) runs.Add(new PdfCore.PdfTextRun("\n"));
                        firstParagraph = false;
                        runs.AddRange(paragraphRuns.Where(run => run.InlineElement == null && run.FormField == null));
                    }
                    runs = runs.Select(run => run.WithScaledFontSize(
                        _balloonFontSize / (run.FontSize?.ToPoints() ?? _balloonFontSize), OfficeLength.Points(_balloonFontSize))).ToList();
                    PdfCore.PdfTextRun label = CreateLabel("Commented [" + comment.Label + "]: ", nativeFontMap);
                    // The comment's own font sets the depth of its first line.
                    label.ContributesLineBoxDescent = runs.Count == 0;
                    runs.Insert(0, label);
                    comment.Runs = runs;
                    comment.LineHeight = lineHeight ?? NativeBalloonLineHeight;
                }
                foreach (NativeComment cell in _deletedCells.Values) {
                    cell.Runs = new List<PdfCore.PdfTextRun> { CreateLabel("Deleted Cells", nativeFontMap) };
                }
            }

            // Word writes balloon labels in bold in the Balloon Text font. That font is used only when the export can embed it; otherwise the label falls back to Times New Roman.
            // The label takes the family that document text in Times New Roman resolves to, else a family the PDF settings
            // register or substitute for Times New Roman, else its standard font slot. The label is not document text, so it
            // adds no font of its own and reports no substitution. A slot without a font program is drawn unembedded, so when
            // the body font has one, as under a portable resource policy with only the body font registered, the label takes
            // the body font instead.
            private PdfCore.PdfTextRun CreateLabel(string text, NativeFontMap nativeFontMap) {
                OfficeLength fontSize = OfficeLength.Points(_balloonFontSize);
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

            // How much Word shrinks a page to make room for the pane, and where the shrunk page starts below the top of the paper.
            internal (double Scale, double Top) GetPagePlacement(double pageWidth, double pageHeight, double marginRight) =>
                ShowsPane ? _layout.GetPagePlacement(pageWidth, pageHeight, marginRight) : (1D, 0D);

            internal PdfCore.PdfPageOverlay? CreatePageOverlay(PdfCore.PdfPageOverlayContext page) {
                double pageWidth = page.PageWidth;
                double pageHeight = page.PageHeight;
                (double scale, double top) = GetPagePlacement(pageWidth, pageHeight, page.MarginRight);
                double left = ShowsPane ? _layout.ContentLeft : 0D;

                // The pane, bars and balloons are drawn on the page at full size and shrink with it.
                var content = new PdfCore.PdfPageCanvas();
                if (ShowsPane) {
                    double paneLeft = pageWidth - page.MarginRight + _layout.PaneGap;
                    // Word for Windows' pane can end a fraction of a point past the paper.
                    double paneWidth = Math.Min(_layout.PaneWidth, (pageWidth - left) / scale - paneLeft);
                    if (paneWidth > 0D)
                        content.Shape(Filled(OfficeShape.Rectangle(paneWidth, pageHeight), PaneColor),
                            OfficeLength.Points(paneLeft), OfficeLength.Zero);
                }
                DrawChangeBars(content, page, scale);
                if (ShowsPane) DrawBalloons(content, page, scale);
                if (content.Items.Count == 0) return null;
                // Review markup is not document content: tagged output marks it as an artifact.
                var canvas = new PdfCore.PdfPageCanvas();
                canvas.Artifact(artifact => artifact.AddItems(content.Items));
                return new PdfCore.PdfPageOverlay(scale, left, top, canvas.Items);
            }

            private void DrawChangeBars(PdfCore.PdfPageCanvas canvas, PdfCore.PdfPageOverlayContext page, double scale) {
                var lines = new List<(double Top, double Bottom, string Column)>();
                foreach (PdfCore.PdfLayoutAnchorRectangle anchor in page.Anchors)
                    if (TryGetRevisedLineColumn(anchor.Anchor, out string column)) lines.Add((anchor.LineTop, anchor.LineBottom, column));
                lines = lines.OrderBy(line => line.Top).ToList();
                // The bars stand in the middle of the margin, at most half an inch from the text, and on the outside of facing pages.
                bool right = _facingPages && page.PageIndex % 2 == 0;
                double margin = right ? page.MarginRight : page.MarginLeft;
                double x = Math.Max(margin / 2D, margin - 36D);
                if (right) x = page.PageWidth - x;
                double reach = ChangeBarReach / scale;
                for (int index = 0; index < lines.Count;) {
                    // Text in a floating box can reach past the page edge; the bar stops there.
                    double barTop = Math.Max(0D, lines[index].Top);
                    double textBottom = lines[index].Bottom, barBottom = textBottom;
                    // Only the tallest extent in a different column can extend the bar.
                    string longestColumn = lines[index].Column;
                    double secondBottom = double.NegativeInfinity;
                    // One bar covers lines that are less than a tenth of an inch apart, over cell margins and borders. Beside
                    // changed lines of another cell or text box it reaches that far below the shorter of the two.
                    while (++index < lines.Count && lines[index].Top < textBottom + reach - 0.05D) {
                        var line = lines[index];
                        double other = line.Column == longestColumn ? secondBottom : textBottom;
                        if (other > line.Top + 0.05D)
                            barBottom = Math.Max(barBottom, Math.Min(other, line.Bottom) + reach);
                        if (line.Column != longestColumn) {
                            secondBottom = Math.Max(secondBottom, Math.Min(textBottom, line.Bottom));
                            if (line.Bottom > textBottom) longestColumn = line.Column;
                        }
                        textBottom = Math.Max(textBottom, line.Bottom);
                        barBottom = Math.Max(barBottom, textBottom);
                    }
                    double height = Math.Min(barBottom, page.PageHeight) - barTop;
                    if (height > 0D)
                        canvas.Shape(Filled(OfficeShape.Rectangle(ChangeBarWidth, height), OfficeColor.Black),
                            OfficeLength.Points(x), OfficeLength.Points(barTop));
                }
            }

            // Where the text of one comment, or the run its balloon hangs from, stands on a page.
            private readonly record struct CommentPlace(double Left, double Top, double FirstBottom, double Right, double LastTop, double Bottom) {
                internal CommentPlace FirstLine => this with { Right = Left, LastTop = Top, Bottom = FirstBottom };
            }

            // The line a comment's balloon hangs from. A reply without a mark of its own hangs from the comment it answers.
            private bool TryGetBalloonPlace(Dictionary<string, CommentPlace> places, string id, out CommentPlace place) {
                string holder = _borrowedAnchors.TryGetValue(id, out string? parent) ? parent : id;
                if (places.TryGetValue(holder + BalloonEndSuffix, out place)) return true;
                if (!places.TryGetValue(holder + BalloonStartSuffix, out place)) return false;
                place = place.FirstLine;
                return true;
            }

            private bool DrawBalloons(PdfCore.PdfPageCanvas canvas, PdfCore.PdfPageOverlayContext page, double scale) {
                // Each comment's balloon starts level with the line its connector leaves, on the page that line is on.
                var places = new Dictionary<string, CommentPlace>(StringComparer.Ordinal);
                foreach (PdfCore.PdfLayoutAnchorRectangle line in page.Anchors) {
                    int start = line.Anchor.IndexOf(CommentAnchorPrefix, StringComparison.Ordinal);
                    if (start < 0) continue;
                    foreach (string id in line.Anchor.Substring(start + CommentAnchorPrefix.Length).Split(',')) {
                        places[id] = places.TryGetValue(id, out CommentPlace existing)
                            ? existing with { Right = line.Right, LastTop = line.Top, Bottom = line.Bottom }
                            : new CommentPlace(line.Left, line.Top, line.Bottom, line.Right, line.Top, line.Bottom);
                    }
                }
                var balloons = new List<(NativeComment Comment, CommentPlace Place)>();
                foreach (NativeComment comment in _comments.Values)
                    if (comment.Runs != null && TryGetBalloonPlace(places, comment.Id, out CommentPlace own)) balloons.Add((comment, own));
                foreach (NativeComment cell in _deletedCells.Values)
                    if (cell.Runs != null && places.TryGetValue(cell.Id, out CommentPlace own)) balloons.Add((cell, own));
                balloons = balloons.OrderBy(item => item.Place.Bottom).ThenBy(item => item.Comment.Sequence).ToList();
                if (balloons.Count == 0) return false;

                double paneLeft = page.PageWidth - page.MarginRight + _layout.PaneGap;
                double paneBottom = page.PageHeight;
                double balloonLeft = paneLeft + _layout.BalloonInset;
                double balloonWidth = _layout.BalloonWidth;
                // Balloons that together are taller than the pane are drawn with smaller text until they fit, so they never overlap.
                double fit = 1D;
                List<(NativeComment Comment, CommentPlace Place, double Top, double Height, PdfCore.PdfCanvasTextBoxStyle Style, List<PdfCore.PdfTextRun> Runs)> placed;
                for (int attempt = 0; ; attempt++) {
                    placed = PlaceBalloons(balloons, page, fit, balloonWidth);
                    double total = placed.Sum(balloon => balloon.Height) + _layout.BalloonGap * (placed.Count - 1);
                    if (total <= paneBottom || attempt == 8) break;
                    fit *= Math.Max(0.5D, paneBottom / total * 0.98D);
                }
                // Balloons that run past the pane move up, never above it.
                double limit = paneBottom;
                for (int index = placed.Count - 1; index >= 0; index--) {
                    var balloon = placed[index];
                    double balloonTop = Math.Max(0D, Math.Min(balloon.Top, limit - balloon.Height));
                    placed[index] = (balloon.Comment, balloon.Place, balloonTop, balloon.Height, balloon.Style, balloon.Runs);
                    limit = balloonTop - _layout.BalloonGap;
                }

                double reach = page.PageWidth - page.MarginRight + ConnectorReach;
                double lineWidth = _layout.GetConnectorWidth(scale);
                for (int index = 0; index < placed.Count; index++) {
                    var balloon = placed[index];
                    OfficeColor color = balloon.Comment.Resolved ? Tint(AuthorColorOf(balloon.Comment)) : AuthorColorOf(balloon.Comment);
                    if (!_borrowedAnchors.ContainsKey(balloon.Comment.Id)) {
                        double leaveX = balloon.Place.Right, leaveY = balloon.Place.Bottom;
                        if (!_points.Contains(balloon.Comment.Id) && places.TryGetValue(balloon.Comment.Id, out CommentPlace text)) {
                            Bracket(canvas, text.Left, text.Top, text.FirstBottom, color, lineWidth);
                            Bracket(canvas, text.Right, text.LastTop, text.Bottom, color, lineWidth);
                        } else Bracket(canvas, leaveX, balloon.Place.LastTop, leaveY, color, lineWidth);
                        Connector(canvas, leaveX, leaveY, reach, leaveY, color, lineWidth);
                        Connector(canvas, reach, leaveY, balloonLeft, balloon.Top + ConnectorBalloonDrop, color, lineWidth);
                    }
                    canvas.TextBox(balloon.Runs, OfficeLength.Points(balloonLeft), OfficeLength.Points(balloon.Top),
                        OfficeLength.Points(balloonWidth), OfficeLength.Points(balloon.Height), balloon.Style);
                }
                return true;
            }

            private List<(NativeComment Comment, CommentPlace Place, double Top, double Height, PdfCore.PdfCanvasTextBoxStyle Style, List<PdfCore.PdfTextRun> Runs)> PlaceBalloons(
                List<(NativeComment Comment, CommentPlace Place)> balloons,
                PdfCore.PdfPageOverlayContext page, double fit, double balloonWidth) {
                var placed = new List<(NativeComment Comment, CommentPlace Place, double Top, double Height, PdfCore.PdfCanvasTextBoxStyle Style, List<PdfCore.PdfTextRun> Runs)>();
                foreach (var (comment, place) in balloons) {
                    OfficeColor author = AuthorColorOf(comment);
                    List<PdfCore.PdfTextRun> runs = comment.Runs!.Select(run => {
                        PdfCore.PdfTextRun scaled = run.WithLayoutAnchor(null).WithScaledFontSize(fit, OfficeLength.Points(_balloonFontSize));
                        if (comment.Resolved) scaled.SetColor(ResolvedTextColor);
                        return scaled;
                    }).ToList();
                    var style = new PdfCore.PdfCanvasTextBoxStyle {
                        // A deleted-cell balloon is white; comment balloons take the reviewer's tint.
                        Background = comment.IsDeletedCell ? OfficeColor.White : comment.Resolved ? ResolvedFill(author) : Tint(author),
                        BorderColor = comment.Resolved ? Tint(author) : author,
                        BorderWidth = OfficeLength.Points(BalloonBorderWidth),
                        CornerRadius = OfficeLength.Points(BalloonCornerRadius),
                        PaddingLeft = OfficeLength.Points(_layout.BalloonPaddingX),
                        PaddingRight = OfficeLength.Points(_layout.BalloonPaddingX),
                        PaddingTop = OfficeLength.Points(fit * _layout.BalloonPaddingTop),
                        PaddingBottom = OfficeLength.Points(fit * _layout.BalloonPaddingBottom),
                        FontSize = OfficeLength.Points(_balloonFontSize * fit),
                        // Balloon text is single spaced whatever the comment's paragraphs ask for.
                        LineSpacing = new NativeLineSpacing().ToPdfLineSpacing(comment.LineHeight)
                    };
                    double height = Math.Max(fit * 8D, page.MeasureTextBoxHeight(runs, balloonWidth, style));
                    double desired = place.LastTop;
                    double previousBottom = placed.Count == 0 ? 0D : placed[placed.Count - 1].Top + placed[placed.Count - 1].Height + _layout.BalloonGap;
                    placed.Add((comment, place, Math.Max(desired, previousBottom), height, style, runs));
                }
                return placed;
            }

            private static void Bracket(PdfCore.PdfPageCanvas canvas, double x, double top, double bottom, OfficeColor color, double width) {
                if (bottom - top <= 0.01D) return;
                OfficeShape line = OfficeShape.Line(0D, 0D, 0D, bottom - top);
                line.StrokeColor = color;
                line.StrokeWidth = width;
                canvas.Shape(line, OfficeLength.Points(x), OfficeLength.Points(top));
            }

            private void Connector(PdfCore.PdfPageCanvas canvas, double x1, double y1, double x2, double y2, OfficeColor color, double width) {
                if (Math.Abs(x2 - x1) < 0.01D && Math.Abs(y2 - y1) < 0.01D) return;
                OfficeShape line = OfficeShape.Line(x1, y1, x2, y2);
                line.StrokeColor = color;
                line.StrokeWidth = width;
                double dash = width * _layout.ConnectorDash;
                line.SetStrokeDashArray(new[] { dash, dash });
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
                internal int Order { get; set; }
                internal int Sequence { get; set; }
                internal string Label { get; set; } = string.Empty;
                internal bool Resolved { get; set; }
                internal List<PdfCore.PdfTextRun>? Runs { get; set; }
                // The line of the comment's font, for text without line metrics of its own.
                internal double LineHeight { get; set; } = NativeBalloonLineHeight;
            }
        }
    }
}
