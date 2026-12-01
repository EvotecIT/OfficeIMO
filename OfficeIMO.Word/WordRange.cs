using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// A span of visible text in one story of a Word document: the body, a table, a header or footer, a footnote or an endnote.
    /// A range can start and end inside runs and can cross runs and paragraphs.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Get a range from <see cref="WordSearchResult.Ranges"/>, <see cref="WordBookmark.GetRange"/> or
    /// <see cref="WordParagraph.GetRange(int, int)"/>. Offsets count the paragraph's visible text: deleted text and field
    /// instructions are not counted, a tab is one character and a line break is <c>\n</c>.
    /// </para>
    /// <para>
    /// Replacing text through a range moves the other ranges of the same document that follow it, so you can replace
    /// every search hit in document order. A range whose text was replaced by another range, or edited outside the range
    /// API, throws <see cref="InvalidOperationException"/> when used.
    /// </para>
    /// <para>
    /// Edits that cannot be made safely throw <see cref="InvalidOperationException"/> and leave the text unchanged:
    /// replacing or linking field results, tracked insertions or deletions, equations, drawings, footnote references or
    /// part of a content control, and joining paragraphs across a table or a section break.
    /// </para>
    /// </remarks>
    public sealed class WordRange {
        private const string ParagraphSeparator = "\n";

        private readonly WordDocument _document;
        private readonly OfficeXmlNode _bookmarkAnchor;
        private OfficeXmlNode Anchor => _document.ReadRetainedNode(_bookmarkAnchor);
        private OfficeXmlNode _startNode;
        private int _start;
        private OfficeXmlNode _endNode;
        private int _end;
        private int _version;
        // Fields open at each paragraph start, recorded by the search that found this range or filled on first use.
        private IReadOnlyDictionary<OfficeXmlNode, int>? _fieldDepths;

        internal static WordRange FromBookmark(WordDocument document, OfficeXmlNode anchor, OfficeXmlNode endMarker) {
            (OfficeXmlNode startParagraph, int start) = LocateMarker(anchor, isStart: true);
            (OfficeXmlNode endParagraph, int endOffset) = endMarker.Exists ? LocateMarker(endMarker, isStart: false) : (startParagraph, start);
            bool endFirst = startParagraph == endParagraph ? endOffset < start : GetParagraphsBetween(startParagraph, endParagraph) == null;
            if (endFirst) (endParagraph, endOffset) = (startParagraph, start);
            return new WordRange(document, startParagraph, start, endParagraph, endOffset, anchor);
        }

        private static (OfficeXmlNode Paragraph, int Offset) LocateMarker(OfficeXmlNode marker, bool isStart) {
            const int w = WordXml.W;
            OfficeXmlNode paragraph = marker.Ancestor(w, "p");
            if (paragraph.Exists) {
                var positions = new Dictionary<OfficeXmlNode, int>();
                int index = 0;
                foreach (OfficeXmlNode element in paragraph.DescendantElements()) positions[element] = index++;
                int markerPosition = positions[marker];
                int offset = 0;
                foreach (WordTextAtom atom in WordTextMap.Build(paragraph).Atoms) {
                    if (positions.TryGetValue(atom.Element, out int atomPosition) && atomPosition < markerPosition) offset = atom.End;
                }
                return (paragraph, offset);
            }

            // A marker between paragraphs starts at the next paragraph or ends at the previous one.
            for (OfficeXmlNode current = marker; current.Parent.Exists; current = current.Parent) {
                for (OfficeXmlNode sibling = isStart ? current.NextSibling : current.PreviousSibling;
                    sibling.Exists; sibling = isStart ? sibling.NextSibling : sibling.PreviousSibling) {
                    OfficeXmlNode found = sibling.Is(w, "p") && sibling.IsModelElement() ? sibling : isStart
                        ? sibling.ModelDescendants("p").FirstOrDefault() : sibling.ModelDescendants("p").LastOrDefault();
                    if (found.Exists) return (found, isStart ? 0 : WordTextMap.Build(found).Text.Length);
                }
                if (IsStoryRoot(current.Parent, includeTextBox: false)) break;
            }
            throw new InvalidOperationException("The bookmark is not next to any paragraph.");
        }

        internal WordRange(WordDocument document, OfficeXmlNode startParagraph, int start, OfficeXmlNode endParagraph, int end,
            OfficeXmlNode anchor = default, IReadOnlyDictionary<OfficeXmlNode, int>? fieldDepths = null) {
            _document = document;
            _fieldDepths = fieldDepths;
            _startNode = document.TrackRetainedNode(startParagraph);
            _start = start;
            _endNode = document.TrackRetainedNode(endParagraph);
            _end = end;
            _bookmarkAnchor = document.TrackRetainedNode(anchor);
            _version = document.RangeEdits.Count;
        }

        internal WordRange(WordParagraph paragraph, int start, int end) {
            _document = paragraph._document;
            _startNode = _endNode = _document.TrackRetainedNode(paragraph.ParagraphNode);
            _start = start;
            _end = end;
            _version = _document.RangeEdits.Count;
        }

        /// <summary>Gets the visible text of the range. Paragraph breaks inside the range are returned as <c>\n</c>.</summary>
        public string Text {
            get {
                Sync();
                if (_startNode == _endNode) {
                    return WordTextMap.Build(_startNode).Text.Substring(_start, _end - _start);
                }

                List<OfficeXmlNode> paragraphs = GetRangeNodes();
                var parts = new List<string>(paragraphs.Count);
                for (int index = 0; index < paragraphs.Count; index++) {
                    string text = WordTextMap.Build(paragraphs[index]).Text;
                    if (index == 0) text = text.Substring(_start);
                    else if (index == paragraphs.Count - 1) text = text.Substring(0, _end);
                    parts.Add(text);
                }
                return string.Join(ParagraphSeparator, parts);
            }
        }

        /// <summary>
        /// Returns a range from the start of this range to the end of <paramref name="end"/>, such as a span across several paragraphs.
        /// </summary>
        /// <param name="end">A range in the same story that does not start before this range.</param>
        /// <returns>The combined range.</returns>
        public WordRange ExtendTo(WordRange end) {
            ArgumentNullException.ThrowIfNull(end);
            if (!ReferenceEquals(end._document, _document)) throw new ArgumentException("The range belongs to another document.", nameof(end));
            Sync();
            end.Sync();
            if (Compare(_startNode, _start, end._endNode, end._end) > 0) {
                throw new ArgumentException("The end range must not start before this range.", nameof(end));
            }
            return new WordRange(_document, _startNode, _start, end._endNode, end._end, default, _fieldDepths ?? end._fieldDepths);
        }

        /// <summary>
        /// Replaces the text of the range. The new text takes the formatting of the first replaced character, or of the
        /// character before an empty range. <c>\t</c> becomes a tab and <c>\n</c> a line break.
        /// </summary>
        /// <param name="text">Replacement text. An empty string deletes the range text.</param>
        /// <returns>This range, now covering the new text.</returns>
        public WordRange Replace(string text) {
            ArgumentNullException.ThrowIfNull(text);
            Sync();
            EditPlan plan = PlanEdit();
            OfficeXmlNode properties = plan.FormatSource.WChild("rPr").Clone(preserveMarkup: true);
            List<OfficeXmlNode> content = CreateTextContent(text, properties);
            ApplyEdit(content, stripHyperlinkStyle: plan.FormatSource.Ancestor(W, "hyperlink").Exists);
            return this;
        }

        /// <summary>
        /// Replaces the text of the range with content added through a paragraph: formatted text, hyperlinks, images or fields.
        /// </summary>
        /// <param name="content">
        /// Adds the replacement content, for example <c>p =&gt; p.AddText("Total").SetBold()</c>. Only inline content is used;
        /// paragraph formatting set on <c>p</c> is ignored.
        /// </param>
        /// <returns>This range, now covering the new content.</returns>
        public WordRange Replace(Action<WordParagraph> content) {
            ArgumentNullException.ThrowIfNull(content);
            Sync();
            EditPlan plan = PlanEdit();
            List<OfficeXmlNode> elements = BuildContent(content);
            if (plan.InsideHyperlink && elements.Any(element => element.Is(W, "hyperlink") || element.ModelDescendants("hyperlink").Any())) {
                throw new InvalidOperationException("A hyperlink cannot be inserted inside another hyperlink.");
            }
            ApplyEdit(elements, stripHyperlinkStyle: false);
            return this;
        }

        /// <summary>
        /// Formats every run of the range. Runs are split at the range edges first, so text outside the range keeps its formatting.
        /// </summary>
        /// <param name="format">Formats one run, for example <c>r =&gt; r.SetBold().SetHighlight(...)</c>.</param>
        /// <returns>This range.</returns>
        public WordRange Format(Action<WordParagraph> format) {
            ArgumentNullException.ThrowIfNull(format);
            Sync();
            List<OfficeXmlNode> paragraphs = GetRangeNodes();
            foreach (OfficeXmlNode paragraph in paragraphs) {
                (int from, int to) = Bounds(paragraph);
                foreach (WordTextAtom atom in BuildForSafety(paragraph).Atoms) {
                    if (atom.Length > 0 && atom.Start < to && atom.End > from &&
                        (atom.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0) {
                        throw Unsafe("it contains a field result or a tracked change");
                    }
                }
            }

            MarkMutation();
            SplitBoundaries();
            var targets = new List<WordParagraph>();
            foreach (OfficeXmlNode paragraph in paragraphs) {
                (int from, int to) = Bounds(paragraph);
                var runs = new HashSet<OfficeXmlNode>();
                foreach (WordTextAtom atom in WordTextMap.Build(paragraph).Atoms) {
                    if (atom.Run.IsNone || atom.Length == 0 || atom.Start >= to || atom.End <= from) continue;
                    if ((atom.Hazard & WordTextHazard.Opaque) != 0) continue;
                    if (runs.Add(atom.Run)) targets.Add(WordParagraph.Wrap(_document, paragraph, atom.Run));
                }
            }
            foreach (WordParagraph target in targets) format(target);
            return this;
        }

        /// <summary>Adds a bookmark that spans the range.</summary>
        /// <param name="name">Bookmark name.</param>
        /// <returns>The created bookmark.</returns>
        public WordBookmark AddBookmark(string name) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Bookmark name cannot be empty.", nameof(name));
            Sync();
            string id = _document.GetNextBookmarkId().ToString(System.Globalization.CultureInfo.InvariantCulture);
            OfficeXmlNode start = CreateMarker("bookmarkStart", id);
            start.SetAttribute(W, "name", name);
            InsertMarkers(start, CreateMarker("bookmarkEnd", id), default);
            OfficeXmlNode paragraph = start.Ancestor(W, "p");
            return new WordBookmark(_document, paragraph.Exists ? paragraph : _startNode, start);
        }

        /// <summary>Adds a comment on the range.</summary>
        /// <param name="author">Comment author.</param>
        /// <param name="initials">Author initials.</param>
        /// <param name="text">Comment text.</param>
        /// <returns>The created comment.</returns>
        public WordComment AddComment(string author, string initials, string text) {
            ArgumentNullException.ThrowIfNull(text);
            return AddComment(author, initials, paragraph => paragraph.AddText(text));
        }

        /// <summary>Adds a comment on the range with a formatted body.</summary>
        /// <param name="author">Comment author.</param>
        /// <param name="initials">Author initials.</param>
        /// <param name="content">
        /// Writes the comment body into its first paragraph, for example <c>p =&gt; p.AddText("Check ").AddText("this").SetBold()</c>.
        /// </param>
        /// <returns>The created comment.</returns>
        public WordComment AddComment(string author, string initials, Action<WordParagraph> content) {
            ArgumentNullException.ThrowIfNull(content);
            Sync();
            OfficeXmlNode root = RequireStoryRoot(_startNode);
            if (root.LocalName is "hdr" or "ftr" or "comment") {
                throw new InvalidOperationException("Word does not support comments in headers, footers or comments.");
            }
            ValidateMarkerBoundaries();
            WordComment comment = WordComment.Create(_document, author, initials, content);
            Sync();
            string id = comment.Id ?? throw new InvalidOperationException("The comment has no identifier.");
            OfficeXmlNode run = _startNode.CreateElement(W, "r");
            OfficeXmlNode reference = run.Append(run.CreateElement(W, "commentReference"));
            reference.SetAttribute(W, "id", id);
            InsertMarkers(CreateMarker("commentRangeStart", id), CreateMarker("commentRangeEnd", id), run);
            return comment;
        }

        /// <summary>Turns the range text into a hyperlink to an external address. The text keeps its formatting and gets the Hyperlink character style.</summary>
        /// <param name="uri">Link target.</param>
        /// <returns>The created hyperlink.</returns>
        public WordHyperLink AddHyperLink(Uri uri) {
            ArgumentNullException.ThrowIfNull(uri);
            return AddHyperLink(paragraph => {
                WordPartView part = WordPackageView.PartContaining(_document, paragraph)
                    ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
                OfficeXmlNode hyperlink = paragraph.CreateElement(W, "hyperlink");
                hyperlink.SetAttribute(R, "id", part.AddHyperlinkRelationship(uri.OriginalString, isExternal: true));
                return hyperlink;
            });
        }

        /// <summary>Turns the range text into a link to a bookmark in the document. The text keeps its formatting and gets the Hyperlink character style.</summary>
        /// <param name="anchor">Name of the target bookmark.</param>
        /// <returns>The created hyperlink.</returns>
        public WordHyperLink AddHyperLink(string anchor) {
            if (string.IsNullOrWhiteSpace(anchor)) throw new ArgumentException("Anchor cannot be empty.", nameof(anchor));
            return AddHyperLink(paragraph => {
                OfficeXmlNode hyperlink = paragraph.CreateElement(W, "hyperlink");
                hyperlink.SetAttribute(W, "anchor", anchor);
                return hyperlink;
            });
        }

        private WordHyperLink AddHyperLink(Func<OfficeXmlNode, OfficeXmlNode> create) {
            Sync();
            if (_startNode != _endNode || _start == _end) {
                throw Unsafe("a hyperlink needs non-empty text within one paragraph");
            }
            EditPlan plan = PlanEdit();
            if (plan.InsideHyperlink || plan.Removed.Any(element => element.Ancestor(W, "hyperlink").Exists)) {
                throw Unsafe("it is already part of a hyperlink");
            }

            MarkMutation();
            SplitBoundaries();
            plan = PlanEdit();
            OfficeXmlNode parent = plan.StartNode.Parent;
            List<OfficeXmlNode> top = plan.TopLevel;
            if (parent.IsNone || top.Any(element => element.Parent != parent)) {
                throw Unsafe("its text is split across different containers");
            }

            OfficeXmlNode hyperlink = create(_startNode);
            hyperlink.SetAttribute(W, "history", "true");
            parent.InsertBefore(hyperlink, top[0]);
            foreach (OfficeXmlNode element in top) {
                Move(element, hyperlink);
                if (element.Is(W, "r")) WordHyperLink.ApplyHyperlinkStyle(element);
            }
            return new WordHyperLink(_document, _startNode, hyperlink);
        }

        private void Sync() {
            OfficeXmlNode originalStart = _startNode;
            List<WordRangeEdit> edits = _document.RangeEdits;
            for (; _version < edits.Count; _version++) {
                WordRangeEdit edit = edits[_version];
                if (!edit.TryMap(_document, ref _startNode, ref _start) || !edit.TryMap(_document, ref _endNode, ref _end)) {
                    _version = edits.Count;
                    throw new InvalidOperationException("The range no longer exists: another edit replaced its text.");
                }
            }
            _startNode = _document.ReadRetainedNode(_startNode);
            _endNode = _document.ReadRetainedNode(_endNode);
            if (_startNode != originalStart) _fieldDepths = null;
            if (_startNode.Parent.IsNone || _endNode.Parent.IsNone ||
                _end > WordTextMap.Build(_endNode).Text.Length || _start > WordTextMap.Build(_startNode).Text.Length ||
                (_startNode == _endNode && _start > _end)) {
                throw new InvalidOperationException("The range no longer matches the document: its text was edited outside the range.");
            }
        }

        internal bool IsEmpty => _startNode == _endNode && _start == _end;

        /// <summary>Throws when <see cref="Replace(string)"/> cannot edit the range safely.</summary>
        internal void ValidateReplace() {
            Sync();
            PlanEdit();
        }

        private static InvalidOperationException Unsafe(string reason) =>
            new InvalidOperationException($"The range cannot be edited safely: {reason}.");

        private (int From, int To) Bounds(OfficeXmlNode paragraph) {
            int from = paragraph == _startNode ? _start : 0;
            int to = paragraph == _endNode ? _end : WordTextMap.Build(paragraph).Text.Length;
            return (from, to);
        }

        private List<OfficeXmlNode> GetRangeNodes() {
            if (_startNode == _endNode) return new List<OfficeXmlNode> { _startNode };
            return GetParagraphsBetween(_startNode, _endNode)
                ?? throw new InvalidOperationException("The range no longer matches the document: its end comes before its start.");
        }

        internal static OfficeXmlNode FindStoryRoot(OfficeXmlNode paragraph) =>
            paragraph.Ancestors().FirstOrDefault(node => IsStoryRoot(node, includeTextBox: true));

        private static bool IsStoryRoot(OfficeXmlNode node, bool includeTextBox) =>
            node.NamespaceId == WordXml.W && (node.LocalName is "body" or "hdr" or "ftr" or "footnote" or "endnote" or "comment" ||
                includeTextBox && node.LocalName == "txbxContent");

        private static OfficeXmlNode RequireStoryRoot(OfficeXmlNode paragraph) =>
            FindStoryRoot(paragraph) is { Exists: true } root ? root
            : throw new InvalidOperationException("The paragraph is not part of a document story.");

        /// <summary>Paragraphs from <paramref name="start"/> to <paramref name="end"/> in document order, or <c>null</c> when <paramref name="end"/> comes first.</summary>
        private static List<OfficeXmlNode>? GetParagraphsBetween(OfficeXmlNode start, OfficeXmlNode end) {
            OfficeXmlNode root = RequireStoryRoot(start);
            if (RequireStoryRoot(end) != root) {
                throw new ArgumentException("A range cannot span different stories, such as the body and a header.");
            }
            List<OfficeXmlNode>? result = null;
            foreach (OfficeXmlNode paragraph in root.DescendantElements(excludeUnknownContent: true)) {
                if (!paragraph.Is(WordXml.W, "p")) continue;
                if (result == null) {
                    if (paragraph == end && paragraph != start) return null;
                    if (paragraph != start) continue;
                    result = new List<OfficeXmlNode>();
                }
                if (FindStoryRoot(paragraph) != root) continue;
                result.Add(paragraph);
                if (paragraph == end) return result;
            }
            return null;
        }

        private static int Compare(OfficeXmlNode first, int firstOffset, OfficeXmlNode second, int secondOffset) {
            if (first == second) return firstOffset.CompareTo(secondOffset);
            return GetParagraphsBetween(first, second) != null ? -1 : 1;
        }

        private void MarkMutation() {
            if (_document._ownedModel is { } model) {
                WordOwnedEdits.PrepareBodyEdit(model);
                model.MarkChanged();
            }
        }

        // ---- Splitting ----

        private void SplitBoundaries() {
            SplitAt(_endNode, _end);
            SplitAt(_startNode, _start);
        }

        /// <summary>Makes the character at <paramref name="offset"/> start its own run. Text is unchanged.</summary>
        private static void SplitAt(OfficeXmlNode paragraph, int offset) {
            WordTextAtom? atom = WordTextMap.Build(paragraph).AtomAt(offset);
            if (atom == null || !atom.Run.Is(W, "r")) return;
            OfficeXmlNode element = atom.Element;
            if (atom.Start < offset) {
                if (!element.Is(W, "t")) throw Unsafe("it starts or ends inside a non-text element");
                element = SplitText(element, offset - atom.Start);
            }
            SplitRunBefore(atom.Run, element);
        }

        private static OfficeXmlNode SplitText(OfficeXmlNode text, int index) {
            string visible = WordParagraph.ReadVisibleText(text);
            text.SetInnerText(visible.Substring(0, index));
            text.SetAttribute(Xml, "space", "preserve");
            OfficeXmlNode right = text.Parent.CreateElement(W, "t");
            right.SetInnerText(visible.Substring(index));
            right.SetAttribute(Xml, "space", "preserve");
            return text.InsertAfterSelf(right);
        }

        private static void SplitRunBefore(OfficeXmlNode run, OfficeXmlNode element) {
            bool hasContentBefore = false;
            for (OfficeXmlNode previous = element.PreviousSibling; previous.Exists; previous = previous.PreviousSibling) {
                if (!previous.Is(W, "rPr")) {
                    hasContentBefore = true;
                    break;
                }
            }
            if (!hasContentBefore) return;

            OfficeXmlNode second = CloneInlineShell(run, run.WChild("rPr"));
            for (OfficeXmlNode current = element; current.Exists;) {
                OfficeXmlNode next = current.NextSibling;
                Move(current, second);
                current = next;
            }
            run.InsertAfterSelf(second);
        }

        // ---- Markers (bookmarks and comments) ----

        private OfficeXmlNode CreateMarker(string localName, string id) {
            OfficeXmlNode marker = _startNode.CreateElement(W, localName);
            marker.SetAttribute(W, "id", id);
            return marker;
        }

        private void ValidateMarkerBoundaries() {
            if (IsEmpty) {
                WordTextAtom? inside = BuildForSafety(_startNode).AtomAt(_start);
                if (inside != null && inside.Start < _start && inside.Hazard != WordTextHazard.None)
                    throw Unsafe("it falls inside a field result, tracked change or embedded object");
                return;
            }
            WordTextAtom? first = FirstAtom();
            WordTextAtom? last = LastAtom();
            if ((first != null && (first.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0) ||
                (last != null && (last.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0))
                throw Unsafe("it starts or ends inside a field result or tracked change");
        }

        private WordTextAtom? FirstAtom() => BuildForSafety(_startNode).AtomAt(_start);

        private WordTextAtom? LastAtom() => _end > 0 ? BuildForSafety(_endNode).AtomAt(_end - 1) : null;

        /// <summary>Maps a paragraph together with fields left open by earlier paragraphs in its story.</summary>
        private WordTextMap BuildForSafety(OfficeXmlNode paragraph) {
            if (_fieldDepths == null || !_fieldDepths.TryGetValue(paragraph, out int depth)) {
                var depths = _fieldDepths == null ? new Dictionary<OfficeXmlNode, int>() : new Dictionary<OfficeXmlNode, int>(_fieldDepths.Count);
                if (_fieldDepths != null) {
                    foreach (KeyValuePair<OfficeXmlNode, int> known in _fieldDepths) depths[known.Key] = known.Value;
                }
                WordTextMap.GetEnteringFieldDepths(RequireStoryRoot(paragraph), depths);
                _fieldDepths = depths;
                depth = depths.TryGetValue(paragraph, out int found) ? found : 0;
            }
            return WordTextMap.Build(paragraph, depth);
        }

        private void InsertMarkers(OfficeXmlNode startMarker, OfficeXmlNode endMarker, OfficeXmlNode afterEnd) {
            ValidateMarkerBoundaries();
            MarkMutation();
            if (IsEmpty) {
                if (_start < WordTextMap.Build(_startNode).Text.Length) SplitAt(_startNode, _start);
                InsertAtPoint(startMarker);
                startMarker.InsertAfterSelf(endMarker);
            } else {
                SplitBoundaries();
                WordTextAtom? first = FirstAtom();
                if (first != null) first.InlineNode.Parent.InsertBefore(startMarker, first.InlineNode);
                else _startNode.Append(startMarker);

                WordTextAtom? last = LastAtom();
                if (last != null) last.InlineNode.InsertAfterSelf(endMarker);
                else InsertAtParagraphStart(_endNode, endMarker);
            }
            if (afterEnd.Exists) endMarker.InsertAfterSelf(afterEnd);
        }

        /// <summary>Inserts an element after its bookmark anchor, after the previous character, or at the paragraph start.</summary>
        private void InsertAtPoint(OfficeXmlNode element) {
            OfficeXmlNode anchor = Anchor;
            if (anchor.Parent.Exists && anchor.Ancestor(W, "p") == _startNode) {
                anchor.InsertAfterSelf(element);
                return;
            }
            WordTextMap map = WordTextMap.Build(_startNode);
            if (_start > 0) {
                map.AtomAt(_start - 1)!.InlineNode.InsertAfterSelf(element);
            } else if (map.Atoms.FirstOrDefault(atom => atom.Length > 0) is { } next) {
                next.InlineNode.Parent.InsertBefore(element, next.InlineNode);
            } else {
                _startNode.Append(element);
            }
        }

        private static void InsertAtParagraphStart(OfficeXmlNode paragraph, OfficeXmlNode element) {
            OfficeXmlNode properties = paragraph.WChild("pPr");
            paragraph.InsertBefore(element, properties.Exists ? properties.NextSibling : paragraph.FirstChild);
        }

        // ---- Replacement ----

        private sealed class EditPlan {
            internal readonly List<OfficeXmlNode> Removed = new();
            internal readonly List<OfficeXmlNode> Preserved = new();
            internal readonly List<OfficeXmlNode> TopLevel = new();
            internal readonly List<OfficeXmlNode> RemovedParagraphs = new();
            internal readonly List<OfficeXmlNode> BlockMarkers = new();
            internal OfficeXmlNode StartNode;
            internal OfficeXmlNode FormatSource;
            internal bool InsideHyperlink;
        }

        /// <summary>Classifies the range content and throws when removing it could damage the document.</summary>
        private EditPlan PlanEdit() {
            var plan = new EditPlan();
            List<OfficeXmlNode> paragraphs = GetRangeNodes();
            OfficeXmlNode first = paragraphs[0];
            OfficeXmlNode last = paragraphs[paragraphs.Count - 1];
            bool multiple = paragraphs.Count > 1;

            if (multiple) {
                for (OfficeXmlNode sibling = first.NextSibling; sibling != last; sibling = sibling.NextSibling) {
                    if (sibling.IsNone) throw Unsafe("it crosses a table or a different container");
                    if (sibling.Is(W, "p") && sibling.IsModelElement()) plan.RemovedParagraphs.Add(sibling);
                    else if (IsMarker(sibling)) plan.BlockMarkers.Add(sibling);
                    else throw Unsafe($"it crosses a {sibling.LocalName} element");
                }
                plan.RemovedParagraphs.Add(last);
                foreach (OfficeXmlNode removed in plan.RemovedParagraphs) {
                    if (removed.WChild("pPr").WChild("sectPr").Exists) throw Unsafe("it crosses a section break");
                }
            }

            WordTextMap firstMap = BuildForSafety(first);
            WordTextAtom? startAtom = firstMap.AtomAt(_start);
            WordTextAtom? previousAtom = _start > 0 ? firstMap.AtomAt(_start - 1) : null;
            // An empty range continues the formatting of the text before it, like typing does.
            WordTextAtom? formatAtom = IsEmpty ? previousAtom ?? startAtom : startAtom ?? previousAtom;
            plan.FormatSource = formatAtom?.Run ?? default;

            OfficeXmlNode startSdt = default;
            OfficeXmlNode anchor = Anchor;
            if (!IsEmpty || startAtom != null) {
                OfficeXmlNode reference = (startAtom ?? formatAtom)?.InlineNode ?? default;
                startSdt = InlineContentControl(reference);
                plan.InsideHyperlink = reference.Ancestor(W, "hyperlink").Exists;
            } else if (anchor.Exists) {
                plan.InsideHyperlink = anchor.Ancestor(W, "hyperlink").Exists;
            }
            if (multiple && startSdt.Exists) throw Unsafe("it crosses a content control");

            if (IsEmpty) {
                WordTextAtom? neighbour = anchor.Exists ? null : previousAtom ?? startAtom;
                if (neighbour != null && (neighbour.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0)
                    throw Unsafe("its position is inside a field result or tracked change");
                return plan;
            }

            if (!multiple) {
                WordTextAtom lastAtom = firstMap.AtomAt(_end - 1)!;
                CollectZone(plan, first, firstMap, startAtom!.InlineNode, lastAtom.InlineNode, startSdt);
            } else {
                if (startAtom != null) CollectZone(plan, first, firstMap, startAtom.InlineNode, default, startSdt);
                for (int index = 1; index < paragraphs.Count - 1; index++) {
                    OfficeXmlNode middle = paragraphs[index];
                    CollectZone(plan, middle, BuildForSafety(middle), default, default, default);
                }
                WordTextMap lastMap = BuildForSafety(last);
                OfficeXmlNode lastNode = _end > 0 ? lastMap.AtomAt(_end - 1)!.InlineNode : default;
                if (lastNode.Exists) CollectZone(plan, last, lastMap, default, lastNode, default);
                else CollectLeadingMarkers(plan, last);
            }
            if (plan.StartNode.Exists) plan.InsideHyperlink = plan.StartNode.Ancestor(W, "hyperlink").Exists;
            return plan;
        }

        /// <summary>Walks the selected part of a paragraph, including the first and last nodes of the range.</summary>
        private static void CollectZone(EditPlan plan, OfficeXmlNode paragraph, WordTextMap map, OfficeXmlNode startNode,
            OfficeXmlNode endNode, OfficeXmlNode startSdt) {
            var hazardous = new HashSet<OfficeXmlNode>();
            foreach (WordTextAtom atom in map.Atoms) {
                if (atom.Hazard != WordTextHazard.None) hazardous.Add(atom.InlineNode);
            }

            List<OfficeXmlNode> elements = paragraph.DescendantElements().ToList();
            var positions = new Dictionary<OfficeXmlNode, int>(elements.Count);
            for (int index = 0; index < elements.Count; index++) positions[elements[index]] = index;

            OfficeXmlNode first = startNode;
            if (first.Exists) {
                // Include containers that start with the range and end inside it.
                while (IsInlineContainer(first.Parent) && IsFirstContent(first) &&
                    (endNode.IsNone || SubtreeEnd(first.Parent, positions) <= SubtreeEnd(endNode, positions))) {
                    first = first.Parent;
                }
                if (plan.StartNode.IsNone) plan.StartNode = first;
            }

            int from = first.Exists ? positions[first] : 0;
            int to = endNode.Exists ? SubtreeEnd(endNode, positions) : elements.Count;
            int current = from;
            while (current < to) {
                OfficeXmlNode element = elements[current];
                int end = SubtreeEnd(element, positions);
                if (end > to) {
                    // A container that continues past the range: only its covered children are removed.
                    current++;
                    continue;
                }

                bool topLevel = !positions.TryGetValue(element.Parent, out int parentPosition) || parentPosition < from;
                string name = ModelWordName(element);
                switch (name) {
                    case "pPr":
                    case "customXmlPr":
                        current = end;
                        continue;
                    case "r":
                        ClassifyRun(plan, element, hazardous, startSdt, topLevel);
                        current = end;
                        continue;
                    case "hyperlink":
                    case "customXml":
                        if (topLevel) plan.TopLevel.Add(element);
                        current++;
                        continue;
                    case "proofErr":
                        plan.Removed.Add(element);
                        if (topLevel) plan.TopLevel.Add(element);
                        current = end;
                        continue;
                }
                if (IsMarker(element)) {
                    plan.Preserved.Add(element);
                    if (topLevel) plan.TopLevel.Add(element);
                    current = end;
                    continue;
                }

                throw name switch {
                    "sdt" or "sdtContent" or "sdtPr" => Unsafe("it covers a content control boundary"),
                    "ins" or "del" or "moveTo" or "moveFrom" => Unsafe("it contains a tracked change"),
                    "fldSimple" => Unsafe("it contains a field"),
                    _ => Unsafe($"it contains a {element.LocalName} element")
                };
            }
        }

        private static void CollectLeadingMarkers(EditPlan plan, OfficeXmlNode paragraph) {
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (IsMarker(child)) plan.Preserved.Add(child);
            }
        }

        private static void ClassifyRun(EditPlan plan, OfficeXmlNode run, HashSet<OfficeXmlNode> hazardous, OfficeXmlNode startSdt, bool topLevel) {
            if (hazardous.Contains(run)) throw Unsafe("it contains a field result, tracked change, drawing or embedded object");
            foreach (OfficeXmlNode ancestor in run.Ancestors()) {
                string name = ModelWordName(ancestor);
                if (name == "p") break;
                if (name is "ins" or "del" or "moveTo" or "moveFrom") throw Unsafe("it contains a tracked change");
                if (name == "fldSimple") throw Unsafe("it contains a field");
            }
            if (InlineContentControl(run) != startSdt) throw Unsafe("it covers part of a content control");

            bool hasCommentReference = false;
            bool hasText = false;
            foreach (OfficeXmlNode child in run.Children()) {
                string name = ModelWordName(child);
                switch (name) {
                    case "rPr":
                        continue;
                    case "commentReference":
                        hasCommentReference = true;
                        continue;
                    case "t":
                        hasText = true;
                        continue;
                }
                if (name.Length != 0 && WordTextMap.IsPlainRunContent(child)) continue;
                throw name switch {
                    "fldChar" or "instrText" => Unsafe("it contains a field"),
                    "footnoteReference" or "endnoteReference" => Unsafe("it contains a footnote or endnote reference"),
                    _ => Unsafe($"it contains a {child.LocalName} element")
                };
            }

            if (hasCommentReference && !hasText) plan.Preserved.Add(run);
            else plan.Removed.Add(run);
            if (topLevel) plan.TopLevel.Add(run);
        }

        private static string ModelWordName(OfficeXmlNode element) =>
            element.NamespaceId == W && element.IsModelElement() ? element.LocalName : string.Empty;

        private static OfficeXmlNode InlineContentControl(OfficeXmlNode element) {
            for (OfficeXmlNode parent = element.Parent; parent.Exists && !parent.Is(W, "p"); parent = parent.Parent) {
                if (parent.Is(W, "sdt")) return parent;
            }
            return default;
        }

        private static bool IsMarker(OfficeXmlNode element) =>
            ModelWordName(element) is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd";

        private static bool IsInlineContainer(OfficeXmlNode element) => ModelWordName(element) is "hyperlink" or "customXml";

        private static bool IsFirstContent(OfficeXmlNode element) {
            for (OfficeXmlNode previous = element.PreviousSibling; previous.Exists; previous = previous.PreviousSibling) {
                if (!previous.Is(W, "customXmlPr")) return false;
            }
            return true;
        }

        private static int SubtreeEnd(OfficeXmlNode element, Dictionary<OfficeXmlNode, int> positions) {
            OfficeXmlNode last = element;
            while (last.LastChild.Exists) last = last.LastChild;
            return positions[last] + 1;
        }

        private List<OfficeXmlNode> BuildContent(Action<WordParagraph> content) {
            OfficeXmlNode scratch = _startNode.Parent.CreateElement(W, "p");
            _startNode.InsertAfterSelf(scratch);
            WordParagraph view = WordParagraph.Wrap(_document, scratch);
            try {
                content(view);
            } finally {
                scratch = view.ParagraphNode;
                if (scratch.Parent.Exists) scratch.RemoveKeepingLeadingMarkup();
            }
            Sync();
            return scratch.Elements().Where(child => !child.Is(W, "pPr")).ToList();
        }

        private List<OfficeXmlNode> CreateTextContent(string text, OfficeXmlNode properties) {
            var elements = new List<OfficeXmlNode>();
            if (text.Length == 0) return elements;
            OfficeXmlNode run = _startNode.CreateElement(W, "r");
            if (properties.Exists) run.Append(properties);
            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            int segmentStart = 0;
            for (int index = 0; index <= normalized.Length; index++) {
                if (index < normalized.Length && normalized[index] != '\t' && normalized[index] != '\n') continue;
                if (index > segmentStart) {
                    OfficeXmlNode piece = run.Append(run.CreateElement(W, "t"));
                    piece.SetInnerText(normalized.Substring(segmentStart, index - segmentStart));
                    piece.SetAttribute(Xml, "space", "preserve");
                }
                if (index < normalized.Length) run.Append(run.CreateElement(W, normalized[index] == '\t' ? "tab" : "br"));
                segmentStart = index + 1;
            }
            elements.Add(run);
            return elements;
        }

        private void ApplyEdit(List<OfficeXmlNode> content, bool stripHyperlinkStyle) {
            OfficeXmlNode first = _startNode;
            OfficeXmlNode last = _endNode;
            int start = _start;
            int end = _end;
            int suffixLength = WordTextMap.Build(last).Text.Length - end;
            List<OfficeXmlNode> removedParagraphs;

            MarkMutation();
            OfficeXmlNode placeholder = first.CreateElement(W, "r");
            if (IsEmpty) {
                if (_start < WordTextMap.Build(first).Text.Length) SplitAt(first, _start);
                InsertAtPoint(placeholder);
                removedParagraphs = new List<OfficeXmlNode>();
            } else {
                SplitBoundaries();
                EditPlan plan = PlanEdit();
                removedParagraphs = plan.RemovedParagraphs;
                if (plan.StartNode.Exists) plan.StartNode.Parent.InsertBefore(placeholder, plan.StartNode);
                else first.Append(placeholder);

                var touched = new HashSet<OfficeXmlNode>();
                foreach (OfficeXmlNode marker in plan.BlockMarkers.Concat(plan.Preserved)) {
                    if (marker.Parent.Exists) touched.Add(marker.Parent);
                    Move(marker, placeholder.Parent, placeholder);
                }
                foreach (OfficeXmlNode element in plan.Removed) {
                    if (element.Parent.IsNone) continue;
                    touched.Add(element.Parent);
                    element.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                }

                if (removedParagraphs.Count > 0) {
                    foreach (OfficeXmlNode element in last.Elements().Where(child => !child.Is(W, "pPr")).ToList())
                        Move(element, first);
                    foreach (OfficeXmlNode paragraph in removedParagraphs) paragraph.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                }

                foreach (OfficeXmlNode container in touched) RemoveIfEmpty(container);
            }

            bool placeholderInHyperlink = placeholder.Ancestor(W, "hyperlink").Exists;
            foreach (OfficeXmlNode element in content) {
                if (stripHyperlinkStyle && !placeholderInHyperlink && element.Is(W, "r")) {
                    OfficeXmlNode style = element.WChild("rPr").WChild("rStyle");
                    if (style.WVal() == "Hyperlink") style.RemoveKeepingLeadingMarkup();
                }
                Move(element, placeholder.Parent, placeholder);
            }
            placeholder.RemoveKeepingLeadingMarkup();

            int insertedLength = WordTextMap.Build(first).Text.Length - start - suffixLength;
            _document.RangeEdits.Add(new WordRangeEdit(first, start, last, end, insertedLength, removedParagraphs));
            _startNode = _endNode = first;
            _end = start + insertedLength;
            _version = _document.RangeEdits.Count;
        }

        private static void Move(OfficeXmlNode element, OfficeXmlNode destination, OfficeXmlNode before = default) {
            if (element.Parent.Exists && element.Tree is { } tree && ReferenceEquals(tree, destination.Tree)) {
                tree.MoveWithLeadingMarkup(element.Node, destination.Node, before.Node);
                return;
            }
            if (element.Parent.Exists) element.Remove();
            destination.InsertBefore(element, before);
        }

        private static void RemoveIfEmpty(OfficeXmlNode container) {
            while (IsInlineContainer(container)) {
                if (container.Elements().Any(child => !child.Is(W, "customXmlPr"))) return;
                OfficeXmlNode parent = container.Parent;
                if (parent.IsNone) return;
                container.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                container = parent;
            }
        }
    }

    /// <summary>A text replacement made through a <see cref="WordRange"/>, used to move other ranges of the document.</summary>
    internal sealed class WordRangeEdit {
        private readonly OfficeXmlNode _startParagraph;
        private readonly int _start;
        private readonly OfficeXmlNode _endParagraph;
        private readonly int _end;
        private readonly int _insertedLength;
        private readonly List<OfficeXmlNode> _removedParagraphs;

        internal WordRangeEdit(OfficeXmlNode startParagraph, int start, OfficeXmlNode endParagraph, int end, int insertedLength, List<OfficeXmlNode> removedParagraphs) {
            _startParagraph = startParagraph;
            _start = start;
            _endParagraph = endParagraph;
            _end = end;
            _insertedLength = insertedLength;
            _removedParagraphs = removedParagraphs;
        }

        /// <summary>Moves a position recorded before this edit. Returns <c>false</c> when the edit removed it.</summary>
        internal bool TryMap(WordDocument document, ref OfficeXmlNode paragraph, ref int offset) {
            // Replay owned edits before resolving the position into the SDK, where later edits may have been recorded.
            if (_startParagraph.IsSdk && paragraph.Tree != null) paragraph = document.ReadRetainedNode(paragraph);
            if (paragraph == _startParagraph) {
                if (offset <= _start) return true;
                if (_startParagraph != _endParagraph || offset < _end) return false;
                offset = offset - _end + _start + _insertedLength;
                return true;
            }
            if (paragraph == _endParagraph) {
                if (offset < _end) return false;
                paragraph = _startParagraph;
                offset = offset - _end + _start + _insertedLength;
                return true;
            }
            foreach (OfficeXmlNode removed in _removedParagraphs) {
                if (paragraph == removed) return false;
            }
            return true;
        }
    }
}
