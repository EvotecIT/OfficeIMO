using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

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
    [PowerForge.Fluent.Fluent]
    public sealed partial class WordRange {
        private const string ParagraphSeparator = "\n";
        private const int W = WordXml.W;

        private readonly WordDocument _document;
        private OfficeXmlNode _anchor;
        private OfficeXmlNode _startParagraph;
        private int _start;
        private OfficeXmlNode _endParagraph;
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
                if (GetStoryRoot(current) == current.Parent) break;
            }
            throw new InvalidOperationException("The bookmark is not next to any paragraph.");
        }

        internal WordRange(WordDocument document, OfficeXmlNode startParagraph, int start, OfficeXmlNode endParagraph, int end,
            OfficeXmlNode anchor = default, IReadOnlyDictionary<OfficeXmlNode, int>? fieldDepths = null) {
            _document = document;
            _fieldDepths = fieldDepths;
            _startParagraph = document.TrackRetainedNode(startParagraph);
            _start = start;
            _endParagraph = document.TrackRetainedNode(endParagraph);
            _end = end;
            _anchor = document.TrackRetainedNode(anchor);
            _version = document.RangeEdits.Count;
        }

        internal WordRange(WordParagraph paragraph, int start, int end) {
            _document = paragraph._document;
            // The paragraph is recorded now, so edits made through other ranges before this one is used can move it.
            _startParagraph = _endParagraph = _document.TrackRetainedNode(paragraph.ParagraphNode);
            _start = start;
            _end = end;
            _version = _document.RangeEdits.Count;
        }

        /// <summary>Gets the visible text of the range. Paragraph breaks inside the range are returned as <c>\n</c>.</summary>
        public string Text {
            get {
                Sync();
                if (_startParagraph == _endParagraph) {
                    return WordTextMap.Build(_startParagraph).Text.Substring(_start, _end - _start);
                }

                List<OfficeXmlNode> paragraphs = GetParagraphs();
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
            if (Compare(_startParagraph, _start, end._endParagraph, end._end) > 0) {
                throw new ArgumentException("The end range must not start before this range.", nameof(end));
            }
            return new WordRange(_document, _startParagraph, _start, end._endParagraph, end._end, default, _fieldDepths ?? end._fieldDepths);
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
            OfficeXmlNode source = plan.FormatSource;
            OfficeXmlNode properties = source.ModelChild("rPr");
            List<OfficeXmlNode> content = CreateTextContent(_startParagraph, text, properties.IsNone ? default : properties.Clone());
            ApplyEdit(content, stripHyperlinkStyle: !source.IsNone && IsInside(source, "hyperlink"));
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
            if (plan.InsideHyperlink && elements.Any(element => element.IsModel("hyperlink") ||
                    element.DescendantsSkippingExtLst(W, "hyperlink").Any(WordConverterNodes.IsModelElement))) {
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
            List<OfficeXmlNode> paragraphs = GetParagraphs();
            foreach (OfficeXmlNode paragraph in paragraphs) {
                (int from, int to) = Bounds(paragraph);
                foreach (WordTextAtom atom in BuildForSafety(paragraph).Atoms) {
                    if (atom.Length > 0 && atom.Start < to && atom.End > from &&
                        (atom.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0) {
                        throw Unsafe("it contains a field result or a tracked change");
                    }
                }
            }

            BeginEdit();
            SplitBoundaries();
            // A formatting call can move the range's elements, so the bounds are taken before the first call and later
            // paragraphs are read from where the document holds them.
            int start = _start, end = _end, last = paragraphs.Count - 1;
            for (int index = 0; index <= last; index++) {
                OfficeXmlNode current = _document.ReadRetainedNode(paragraphs[index]);
                int from = index == 0 ? start : 0;
                int to = index == last ? end : int.MaxValue;
                var runs = new List<OfficeXmlNode>();
                foreach (WordTextAtom atom in WordTextMap.Build(current).Atoms) {
                    if (atom.Run.IsNone || atom.Length == 0 || atom.Start >= to || atom.End <= from) continue;
                    if ((atom.Hazard & WordTextHazard.Opaque) != 0) continue;
                    if (atom.Run.IsModel("r") && !runs.Contains(atom.Run)) runs.Add(atom.Run);
                }
                foreach (OfficeXmlNode run in runs) {
                    // A formatting call can move elements; the paragraph and run are read where the document holds them.
                    format(WordParagraph.Wrap(_document, _document.ReadRetainedNode(current), _document.ReadRetainedNode(run)));
                }
            }
            Resolve();
            return this;
        }

        /// <summary>Adds a bookmark that spans the range.</summary>
        /// <param name="name">Bookmark name.</param>
        /// <returns>The created bookmark.</returns>
        public WordBookmark AddBookmark(string name) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Bookmark name cannot be empty.", nameof(name));
            Sync();
            string id = _document.GetNextBookmarkId().ToString(System.Globalization.CultureInfo.InvariantCulture);
            Resolve();
            OfficeXmlNode start = _startParagraph.CreateElement(W, "bookmarkStart");
            start.SetAttribute(W, "name", name);
            start.SetAttribute(W, "id", id);
            OfficeXmlNode end = _startParagraph.CreateElement(W, "bookmarkEnd");
            end.SetAttribute(W, "id", id);
            start = InsertMarkers(start, end, default);
            OfficeXmlNode paragraph = start.Parent.AncestorOrSelf(W, "p");
            return CreateBookmark(paragraph.IsNone ? _startParagraph : paragraph, start);
        }

        /// <summary>
        /// Marks the range as editable while the document is restricted to read-only or comments through
        /// <see cref="WordSettings.ProtectionType"/>. For several whole paragraphs, combine their ranges with <see cref="ExtendTo"/>.
        /// </summary>
        /// <param name="editor">
        /// User allowed to edit the region, such as <c>DOMAIN\user</c> or an e-mail address; <see langword="null"/> lets everyone edit it.
        /// </param>
        /// <returns>The created region.</returns>
        public WordEditableRegion AddEditableRegion(string? editor = null) {
            if (editor != null && string.IsNullOrWhiteSpace(editor)) throw new ArgumentException("Editor cannot be empty.", nameof(editor));
            Sync();
            string id = WordEditableRegion.NextId(_document.EnumerateBookmarkStoryRoots());
            Resolve();
            OfficeXmlNode start = _startParagraph.CreateElement(W, "permStart");
            start.SetAttribute(W, "id", id);
            if (editor == null) start.SetAttribute(W, "edGrp", WordEditableRegion.Everyone);
            else start.SetAttribute(W, "ed", editor);
            OfficeXmlNode end = _startParagraph.CreateElement(W, "permEnd");
            end.SetAttribute(W, "id", id);
            return new WordEditableRegion(_document, InsertMarkers(start, end, default));
        }

        /// <summary>Adds a comment on the range.</summary>
        /// <param name="text">Comment text.</param>
        /// <param name="author">Comment author.</param>
        /// <param name="initials">Author initials.</param>
        /// <returns>The created comment.</returns>
        public WordComment AddComment(string text, string author, string initials) {
            ArgumentNullException.ThrowIfNull(text);
            return AddComment(paragraph => paragraph.AddText(text), author, initials);
        }

        /// <summary>Adds a comment on the range with a formatted body.</summary>
        /// <param name="content">
        /// Writes the comment body into its first paragraph, for example <c>p =&gt; p.AddText("Check ").AddText("this").SetBold()</c>.
        /// </param>
        /// <param name="author">Comment author.</param>
        /// <param name="initials">Author initials.</param>
        /// <returns>The created comment.</returns>
        public WordComment AddComment(Action<WordParagraph> content, string author, string initials) {
            ArgumentNullException.ThrowIfNull(content);
            Sync();
            OfficeXmlNode root = GetStoryRoot(_startParagraph);
            if (root.Is(W, "hdr") || root.Is(W, "ftr") || root.Is(W, "comment")) {
                throw new InvalidOperationException("Word does not support comments in headers, footers or comments.");
            }
            ValidateMarkerBoundaries();
            WordComment comment = WordComment.Create(_document, author, initials, content);
            string id = comment.Id ?? throw new InvalidOperationException("The comment has no identifier.");
            Resolve();
            OfficeXmlNode start = _startParagraph.CreateElement(W, "commentRangeStart");
            start.SetAttribute(W, "id", id);
            OfficeXmlNode end = _startParagraph.CreateElement(W, "commentRangeEnd");
            end.SetAttribute(W, "id", id);
            OfficeXmlNode reference = _startParagraph.CreateElement(W, "r");
            reference.Append(reference.CreateElement(W, "commentReference")).SetAttribute(W, "id", id);
            InsertMarkers(start, end, reference);
            return comment;
        }

        /// <summary>Turns the range text into a hyperlink to an external address. The text keeps its formatting and gets the Hyperlink character style.</summary>
        /// <param name="uri">Link target.</param>
        /// <returns>The created hyperlink.</returns>
        public WordHyperlink AddHyperlink(Uri uri) {
            ArgumentNullException.ThrowIfNull(uri);
            return AddLink(null, uri);
        }

        /// <summary>Turns the range text into a link to a bookmark in the document. The text keeps its formatting and gets the Hyperlink character style.</summary>
        /// <param name="bookmarkName">Name of the target bookmark.</param>
        /// <returns>The created link.</returns>
        public WordHyperlink AddBookmarkLink(string bookmarkName) {
            ArgumentException.ThrowIfNullOrWhiteSpace(bookmarkName);
            return AddLink(bookmarkName, null);
        }

        private WordHyperlink AddLink(string? anchor, Uri? uri) {
            Sync();
            if (_startParagraph != _endParagraph || _start == _end) {
                throw Unsafe("a hyperlink needs non-empty text within one paragraph");
            }
            EditPlan plan = PlanEdit();
            if (plan.InsideHyperlink || plan.Removed.Any(element => IsInside(element, "hyperlink"))) {
                throw Unsafe("it is already part of a hyperlink");
            }

            BeginEdit();
            SplitBoundaries();
            plan = PlanEdit();
            OfficeXmlNode parent = plan.StartNode.IsNone ? default : plan.StartNode.Parent;
            List<OfficeXmlNode> top = plan.TopLevel;
            if (parent.IsNone || top.Any(element => element.Parent != parent)) {
                throw Unsafe("its text is split across different containers");
            }

            OfficeXmlNode hyperlink = parent.CreateElement(W, "hyperlink");
            // The attributes go in the order the schema lists them.
            hyperlink.SetAttribute(W, "history", "true");
            if (uri != null) {
                WordPartView part = WordPackageView.PartContaining(_document, _startParagraph)
                    ?? throw new InvalidOperationException("Unable to resolve hyperlink relationship owner.");
                hyperlink.SetAttribute(WordXml.R, "id", part.AddHyperlinkRelationship(uri.OriginalString, isExternal: true));
            } else {
                hyperlink.SetAttribute(W, "anchor", anchor);
            }
            hyperlink = parent.InsertBefore(hyperlink, top[0]);
            foreach (OfficeXmlNode element in top) {
                element.Remove();
                OfficeXmlNode moved = hyperlink.Append(element);
                if (moved.IsModel("r")) WordHyperlink.ApplyHyperlinkStyle(moved);
                // A promoted smart tag or custom XML wrapper carries its runs into the link: style them too.
                else foreach (OfficeXmlNode run in moved.ContentDescendants(W, "r")) WordHyperlink.ApplyHyperlinkStyle(run);
            }
            return new WordHyperlink(_document, _startParagraph, hyperlink);
        }

        internal void Sync() {
            // Edits compare the paragraphs they recorded, so a paragraph an edit removed keeps its identity; the range
            // reads where its paragraphs stand now once every edit is applied.
            List<WordRangeEdit> edits = _document.RangeEdits;
            for (; (_version = _document.NextRangeEdit(_startParagraph, _endParagraph, _version)) < edits.Count; _version++) {
                WordRangeEdit edit = edits[_version];
                if (!edit.TryMap(ref _startParagraph, ref _start) || !edit.TryMap(ref _endParagraph, ref _end)) {
                    _version = edits.Count;
                    throw new InvalidOperationException("The range no longer exists: another edit replaced its text.");
                }
            }
            Resolve();
            if (_startParagraph.Parent.IsNone || _endParagraph.Parent.IsNone ||
                _end > WordTextMap.Build(_endParagraph).Text.Length || _start > WordTextMap.Build(_startParagraph).Text.Length ||
                (_startParagraph == _endParagraph && _start > _end)) {
                throw new InvalidOperationException("The range no longer matches the document: its text was edited outside the range.");
            }
        }

        /// <summary>
        /// Reads the range's elements again where the document holds them now, following elements that moved to another
        /// tree or to the copy a disposed document keeps.
        /// </summary>
        private void Resolve() {
            _startParagraph = _document.ReadRetainedNode(_startParagraph);
            _endParagraph = _document.ReadRetainedNode(_endParagraph);
            _anchor = _document.ReadRetainedNode(_anchor);
        }

        /// <summary>Records an edit of the owned tree, so saving writes it.</summary>
        private void BeginEdit() {
            if (_startParagraph.Tree == null || _document._ownedModel is not { } model) return;
            WordOwnedEdits.PrepareBodyEdit(model);
            model.MarkChanged();
        }

        internal bool IsEmpty => _startParagraph == _endParagraph && _start == _end;

        /// <summary>Throws when <see cref="Replace(string)"/> cannot edit the range safely.</summary>
        internal void ValidateReplace() {
            Sync();
            PlanEdit();
        }

        private static InvalidOperationException Unsafe(string reason) =>
            new InvalidOperationException($"The range cannot be edited safely: {reason}.");

        /// <summary>Whether a <c>w:</c> element with this name is an ancestor of <paramref name="element"/>.</summary>
        private static bool IsInside(OfficeXmlNode element, string localName) => !element.Parent.AncestorOrSelf(W, localName).IsNone;

        /// <summary>The nearest inline content control holding <paramref name="element"/>, the nearest <c>w:sdt</c> ancestor at run level.</summary>
        private static OfficeXmlNode RunContentControlOf(OfficeXmlNode element) {
            foreach (OfficeXmlNode ancestor in element.Ancestors()) {
                if (ancestor.IsRunContentControl()) return ancestor;
            }
            return default;
        }

        private (int From, int To) Bounds(OfficeXmlNode paragraph) {
            int from = paragraph == _startParagraph ? _start : 0;
            int to = paragraph == _endParagraph ? _end : WordTextMap.Build(paragraph).Text.Length;
            return (from, to);
        }

        private List<OfficeXmlNode> GetParagraphs() {
            if (_startParagraph == _endParagraph) return new List<OfficeXmlNode> { _startParagraph };
            return GetParagraphsBetween(_startParagraph, _endParagraph)
                ?? throw new InvalidOperationException("The range no longer matches the document: its end comes before its start.");
        }

        internal static OfficeXmlNode GetStoryRoot(OfficeXmlNode paragraph) {
            foreach (OfficeXmlNode ancestor in paragraph.Ancestors()) {
                if (ancestor.NamespaceId == W && ancestor.LocalName is "body" or "hdr" or "ftr" or "footnote" or "endnote" or "comment" or "txbxContent") {
                    return ancestor;
                }
            }
            throw new InvalidOperationException("The paragraph is not part of a document story.");
        }

        /// <summary>Paragraphs from <paramref name="start"/> to <paramref name="end"/> in document order, or <c>null</c> when <paramref name="end"/> comes first.</summary>
        internal static List<OfficeXmlNode>? GetParagraphsBetween(OfficeXmlNode start, OfficeXmlNode end) {
            OfficeXmlNode root = GetStoryRoot(start);
            if (GetStoryRoot(end) != root) {
                throw new ArgumentException("A range cannot span different stories, such as the body and a header.");
            }
            List<OfficeXmlNode>? result = null;
            // Paragraphs of the story itself: those inside extension lists and unknown markup don't count.
            foreach (OfficeXmlNode paragraph in root.DescendantElements(excludeUnknownContent: true)) {
                if (!paragraph.Is(W, "p")) continue;
                if (result == null) {
                    if (paragraph == end && paragraph != start) return null;
                    if (paragraph != start) continue;
                    result = new List<OfficeXmlNode>();
                }
                if (GetStoryRoot(paragraph) != root) continue;
                result.Add(paragraph);
                if (paragraph == end) return result;
            }
            return null;
        }

        private static int Compare(OfficeXmlNode first, int firstOffset, OfficeXmlNode second, int secondOffset) {
            if (first == second) return firstOffset.CompareTo(secondOffset);
            return GetParagraphsBetween(first, second) != null ? -1 : 1;
        }

        // ---- Splitting ----

        private void SplitBoundaries() {
            SplitAt(_endParagraph, _end);
            SplitAt(_startParagraph, _start);
        }

        /// <summary>Makes the character at <paramref name="offset"/> start its own run. Text is unchanged.</summary>
        internal static void SplitAt(OfficeXmlNode paragraph, int offset) {
            WordTextMap map = WordTextMap.Build(paragraph);
            WordTextAtom? atom = map.AtomAt(offset);
            if (atom == null || !atom.Run.IsModel("r")) return;
            OfficeXmlNode element = atom.Element;
            if (atom.Start < offset) {
                if (!element.IsModel("t")) throw Unsafe("it starts or ends inside a non-text element");
                element = SplitText(element, offset - atom.Start);
            }
            SplitRunBefore(atom.Run, element);
        }

        private static OfficeXmlNode SplitText(OfficeXmlNode text, int index) {
            string visible = WordParagraph.ReadVisibleText(text);
            text.SetInnerText(visible.Substring(0, index));
            text.SetAttribute(WordXml.Xml, "space", "preserve");
            OfficeXmlNode right = text.Parent.CreateElement(W, "t");
            right.SetInnerText(visible.Substring(index));
            right.SetAttribute(WordXml.Xml, "space", "preserve");
            return text.InsertAfterSelf(right);
        }

        private static void SplitRunBefore(OfficeXmlNode run, OfficeXmlNode element) {
            bool hasContentBefore = false;
            for (OfficeXmlNode previous = element.PreviousSibling; !previous.IsNone; previous = previous.PreviousSibling) {
                if (!previous.IsModel("rPr")) {
                    hasContentBefore = true;
                    break;
                }
            }
            if (!hasContentBefore) return;

            OfficeXmlNode second = run.Parent.CreateElement(W, "r");
            foreach (WordXmlAttribute attribute in WordXmlNodes.Attributes(run)) {
                WordXmlNodes.SetAttribute(second, attribute.Prefix, attribute.NamespaceUri, attribute.LocalName, attribute.Value);
            }
            OfficeXmlNode properties = run.ModelChild("rPr");
            if (!properties.IsNone) second.Append(properties.Clone());
            var moved = new List<OfficeXmlNode>();
            for (OfficeXmlNode current = element; !current.IsNone; current = current.NextSibling) moved.Add(current);
            foreach (OfficeXmlNode child in moved) {
                child.Remove();
                second.Append(child);
            }
            run.InsertAfterSelf(second);
        }

        // ---- Markers (bookmarks and comments) ----

        private void ValidateMarkerBoundaries() {
            if (IsEmpty) {
                WordTextMap map = BuildForSafety(_startParagraph);
                WordTextAtom? inside = map.AtomAt(_start);
                if (inside != null && inside.Start < _start && inside.Hazard != WordTextHazard.None) {
                    throw Unsafe("it falls inside a field result, tracked change or embedded object");
                }
                return;
            }
            WordTextAtom? first = FirstAtom();
            WordTextAtom? last = LastAtom();
            if ((first != null && (first.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0) ||
                (last != null && (last.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0)) {
                throw Unsafe("it starts or ends inside a field result or tracked change");
            }
        }

        private WordTextAtom? FirstAtom() {
            WordTextMap map = BuildForSafety(_startParagraph);
            return _start < map.Text.Length ? map.AtomAt(_start) : null;
        }

        private WordTextAtom? LastAtom() => _end > 0 ? BuildForSafety(_endParagraph).AtomAt(_end - 1) : null;

        /// <summary>Maps a paragraph with the fields left open by earlier paragraphs, for the checks that decide whether an edit is safe.</summary>
        private WordTextMap BuildForSafety(OfficeXmlNode paragraph) {
            if (_fieldDepths == null || !_fieldDepths.TryGetValue(paragraph, out int depth)) {
                // One pass over the story serves every later check on this range, instead of one walk per paragraph.
                var depths = _fieldDepths == null ? new Dictionary<OfficeXmlNode, int>() : new Dictionary<OfficeXmlNode, int>(_fieldDepths.Count);
                if (_fieldDepths != null) {
                    foreach (KeyValuePair<OfficeXmlNode, int> known in _fieldDepths) depths[known.Key] = known.Value;
                }
                WordTextMap.GetEnteringFieldDepths(GetStoryRoot(paragraph), depths);
                _fieldDepths = depths;
                depth = depths.TryGetValue(paragraph, out int found) ? found : 0;
            }
            return WordTextMap.Build(paragraph, depth);
        }

        /// <summary>Inserts the markers around the range and returns the start marker as the document holds it.</summary>
        private OfficeXmlNode InsertMarkers(OfficeXmlNode startMarker, OfficeXmlNode endMarker, OfficeXmlNode afterEnd) {
            ValidateMarkerBoundaries();
            BeginEdit();
            if (IsEmpty) {
                if (_start < WordTextMap.Build(_startParagraph).Text.Length) SplitAt(_startParagraph, _start);
                startMarker = InsertAtPoint(startMarker);
                endMarker = startMarker.InsertAfterSelf(endMarker);
            } else {
                SplitBoundaries();
                WordTextAtom? first = FirstAtom();
                startMarker = first != null
                    ? first.InlineNode.Parent.InsertBefore(startMarker, first.InlineNode)
                    : _startParagraph.Append(startMarker);

                WordTextAtom? last = LastAtom();
                endMarker = last != null ? last.InlineNode.InsertAfterSelf(endMarker) : InsertAtParagraphStart(_endParagraph, endMarker);
            }
            if (!afterEnd.IsNone) endMarker.InsertAfterSelf(afterEnd);
            return startMarker;
        }

        /// <summary>Inserts an element at the empty range position: after a bookmark anchor, after the previous character or at the paragraph start.</summary>
        private OfficeXmlNode InsertAtPoint(OfficeXmlNode element) {
            if (!_anchor.IsNone && !_anchor.Parent.IsNone && _anchor.Parent.AncestorOrSelf(W, "p") == _startParagraph) {
                return _anchor.InsertAfterSelf(element);
            }
            WordTextMap map = WordTextMap.Build(_startParagraph);
            if (_start > 0) {
                return map.AtomAt(_start - 1)!.InlineNode.InsertAfterSelf(element);
            }
            if (map.Atoms.FirstOrDefault(atom => atom.Length > 0) is { } next) {
                return next.InlineNode.Parent.InsertBefore(element, next.InlineNode);
            }
            return _startParagraph.Append(element);
        }

        private static OfficeXmlNode InsertAtParagraphStart(OfficeXmlNode paragraph, OfficeXmlNode element) {
            OfficeXmlNode properties = paragraph.ModelChild("pPr");
            return !properties.IsNone ? properties.InsertAfterSelf(element) : paragraph.InsertBefore(element, paragraph.FirstChild);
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

        /// <summary>Classifies the content of the range and throws when removing it could damage the document.</summary>
        private EditPlan PlanEdit() {
            var plan = new EditPlan();
            List<OfficeXmlNode> paragraphs = GetParagraphs();
            OfficeXmlNode first = paragraphs[0];
            OfficeXmlNode last = paragraphs[paragraphs.Count - 1];
            bool multiple = paragraphs.Count > 1;

            if (multiple) {
                for (OfficeXmlNode sibling = first.NextSibling; sibling != last; sibling = sibling.NextSibling) {
                    if (sibling.IsNone) throw Unsafe("it crosses a table or a different container");
                    if (sibling.IsModel("p")) {
                        plan.RemovedParagraphs.Add(sibling);
                    } else if (IsMarker(sibling)) {
                        plan.BlockMarkers.Add(sibling);
                    } else {
                        throw Unsafe($"it crosses a {sibling.LocalName} element");
                    }
                }
                plan.RemovedParagraphs.Add(last);
                foreach (OfficeXmlNode removed in plan.RemovedParagraphs) {
                    if (!removed.ModelChild("pPr").ModelChild("sectPr").IsNone) throw Unsafe("it crosses a section break");
                }
            }

            WordTextMap firstMap = BuildForSafety(first);
            WordTextAtom? startAtom = _start < firstMap.Text.Length ? firstMap.AtomAt(_start) : null;
            WordTextAtom? previousAtom = _start > 0 ? firstMap.AtomAt(_start - 1) : null;
            // An empty range continues the formatting of the text before it, like typing does.
            WordTextAtom? formatAtom = IsEmpty ? previousAtom ?? startAtom : startAtom ?? previousAtom;
            plan.FormatSource = formatAtom != null && formatAtom.Run.IsModel("r") ? formatAtom.Run : default;

            OfficeXmlNode startSdt = default;
            if (!IsEmpty || startAtom != null) {
                OfficeXmlNode reference = startAtom?.InlineNode ?? formatAtom?.InlineNode ?? default;
                if (!reference.IsNone) {
                    startSdt = RunContentControlOf(reference);
                    plan.InsideHyperlink = IsInside(reference, "hyperlink");
                }
            } else if (!_anchor.IsNone) {
                plan.InsideHyperlink = IsInside(_anchor, "hyperlink");
            }
            if (multiple && !startSdt.IsNone) throw Unsafe("it crosses a content control");

            if (IsEmpty) {
                WordTextAtom? neighbour = !_anchor.IsNone ? null : previousAtom ?? startAtom;
                if (neighbour != null && (neighbour.Hazard & (WordTextHazard.Field | WordTextHazard.TrackedChange)) != 0) {
                    throw Unsafe("its position is inside a field result or tracked change");
                }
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
                if (!lastNode.IsNone) CollectZone(plan, last, lastMap, default, lastNode, default);
                else CollectLeadingMarkers(plan, last);
            }
            // A container covered by the range is removed, so new content lands outside it.
            if (!plan.StartNode.IsNone) plan.InsideHyperlink = IsInside(plan.StartNode, "hyperlink");
            return plan;
        }

        /// <summary>
        /// Walks the content of <paramref name="paragraph"/> from <paramref name="startNode"/> (or the paragraph start)
        /// through <paramref name="endNode"/> (or the paragraph end).
        /// </summary>
        private static void CollectZone(EditPlan plan, OfficeXmlNode paragraph, WordTextMap map, OfficeXmlNode startNode, OfficeXmlNode endNode, OfficeXmlNode startSdt) {
            var hazardous = new HashSet<OfficeXmlNode>();
            foreach (WordTextAtom atom in map.Atoms) {
                if (atom.Hazard != WordTextHazard.None) hazardous.Add(atom.InlineNode);
            }

            List<OfficeXmlNode> elements = paragraph.DescendantElements().ToList();
            var positions = new Dictionary<OfficeXmlNode, int>(elements.Count);
            for (int index = 0; index < elements.Count; index++) positions[elements[index]] = index;

            OfficeXmlNode first = startNode;
            if (!first.IsNone) {
                // Include containers that start with the range and end inside it.
                while ((first.Parent.IsModel("hyperlink") || IsInlineWrapper(first.Parent)) && IsFirstContent(first) &&
                       (endNode.IsNone || SubtreeEnd(first.Parent, positions) <= SubtreeEnd(endNode, positions))) {
                    first = first.Parent;
                }
                if (plan.StartNode.IsNone) plan.StartNode = first;
            }

            int from = !first.IsNone ? positions[first] : 0;
            int to = !endNode.IsNone ? SubtreeEnd(endNode, positions) : elements.Count;
            int index2 = from;
            while (index2 < to) {
                OfficeXmlNode element = elements[index2];
                int end = SubtreeEnd(element, positions);
                if (end > to) {
                    // A container that continues past the range: only its covered children are removed.
                    index2++;
                    continue;
                }

                bool topLevel = element.Parent.IsNone || !positions.TryGetValue(element.Parent, out int parentPosition) || parentPosition < from;
                // Elements the package holds untyped are unknown content, as the typed walk this replaces classified them.
                if (element.NamespaceId == W && element.IsModelElement()) {
                    switch (element.LocalName) {
                        case "pPr":
                        case "customXmlPr":
                        case "smartTagPr":
                            index2 = end;
                            continue;
                        case "r":
                            ClassifyRun(plan, element, hazardous, startSdt, topLevel);
                            index2 = end;
                            continue;
                        case "hyperlink":
                        case "customXml":
                        case "smartTag":
                            if (topLevel) plan.TopLevel.Add(element);
                            index2++;
                            continue;
                        case "proofErr":
                            plan.Removed.Add(element);
                            if (topLevel) plan.TopLevel.Add(element);
                            index2 = end;
                            continue;
                    }
                }

                if (IsMarker(element)) {
                    plan.Preserved.Add(element);
                    if (topLevel) plan.TopLevel.Add(element);
                    index2 = end;
                    continue;
                }

                if (element.NamespaceId == W && element.LocalName is "sdt" or "sdtContent" or "sdtPr") throw Unsafe("it covers a content control boundary");
                if (element.IsTrackedChangeContainer()) throw Unsafe("it contains a tracked change");
                if (element.Is(W, "fldSimple")) throw Unsafe("it contains a field");
                throw Unsafe($"it contains a {element.LocalName} element");
            }
        }

        private static void CollectLeadingMarkers(EditPlan plan, OfficeXmlNode paragraph) {
            foreach (OfficeXmlNode child in paragraph.Elements()) {
                if (child.IsModel("pPr")) continue;
                if (IsMarker(child)) plan.Preserved.Add(child);
            }
        }

        private static void ClassifyRun(EditPlan plan, OfficeXmlNode run, HashSet<OfficeXmlNode> hazardous, OfficeXmlNode startSdt, bool topLevel) {
            if (hazardous.Contains(run)) throw Unsafe("it contains a field result, tracked change, drawing or embedded object");
            foreach (OfficeXmlNode ancestor in run.Ancestors()) {
                if (ancestor.Is(W, "p")) break;
                if (ancestor.IsTrackedChangeContainer()) throw Unsafe("it contains a tracked change");
                if (ancestor.Is(W, "fldSimple")) throw Unsafe("it contains a field");
            }
            if (RunContentControlOf(run) != startSdt) throw Unsafe("it covers part of a content control");

            bool hasCommentReference = false;
            bool hasText = false;
            foreach (OfficeXmlNode child in run.Elements()) {
                if (child.NamespaceId == W && child.IsModelElement()) {
                    switch (child.LocalName) {
                        case "rPr":
                            continue;
                        case "commentReference":
                            hasCommentReference = true;
                            continue;
                        case "t":
                            hasText = true;
                            continue;
                    }
                }
                if (WordTextMap.IsPlainRunContent(child)) continue;
                if (child.NamespaceId == W && child.LocalName is "fldChar" or "instrText") throw Unsafe("it contains a field");
                if (child.NamespaceId == W && child.LocalName is "footnoteReference" or "endnoteReference") {
                    throw Unsafe("it contains a footnote or endnote reference");
                }
                throw Unsafe($"it contains a {child.LocalName} element");
            }

            if (hasCommentReference && !hasText) plan.Preserved.Add(run);
            else plan.Removed.Add(run);
            if (topLevel) plan.TopLevel.Add(run);
        }

        private static bool IsMarker(OfficeXmlNode element) =>
            element.NamespaceId == W && element.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd" &&
            element.IsModelElement();

        private static bool IsFirstContent(OfficeXmlNode element) {
            for (OfficeXmlNode previous = element.PreviousSibling; !previous.IsNone; previous = previous.PreviousSibling) {
                if (!IsInlineWrapperProperties(previous)) return false;
            }
            return true;
        }

        /// <summary>Custom XML and smart tags only wrap runs; an edit treats them as transparent.</summary>
        private static bool IsInlineWrapper(OfficeXmlNode element) => element.IsModel("customXml") || element.IsModel("smartTag");

        private static bool IsInlineWrapperProperties(OfficeXmlNode element) => element.IsModel("customXmlPr") || element.IsModel("smartTagPr");

        private static int SubtreeEnd(OfficeXmlNode element, Dictionary<OfficeXmlNode, int> positions) {
            OfficeXmlNode last = element;
            while (!last.LastChild.IsNone) last = last.LastChild;
            return positions[last] + 1;
        }

        private List<OfficeXmlNode> BuildContent(Action<WordParagraph> content) {
            OfficeXmlNode scratch = _startParagraph.Parent.CreateElement(W, "p");
            scratch = _startParagraph.InsertAfterSelf(scratch);
            try {
                content(WordParagraph.Wrap(_document, scratch));
            } finally {
                // The content can move the scratch paragraph; it is read where the document holds it now.
                scratch = _document.ReadRetainedNode(scratch);
                if (!scratch.IsNone) scratch.Remove();
                Resolve();
            }
            var elements = scratch.Elements().Where(child => !child.IsModel("pPr")).ToList();
            foreach (OfficeXmlNode element in elements) element.Remove();
            return elements;
        }

        private static List<OfficeXmlNode> CreateTextContent(OfficeXmlNode container, string text, OfficeXmlNode properties) {
            var elements = new List<OfficeXmlNode>();
            if (text.Length == 0) return elements;
            OfficeXmlNode run = container.CreateElement(W, "r");
            if (!properties.IsNone) run.Append(properties);
            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            int segmentStart = 0;
            for (int index = 0; index <= normalized.Length; index++) {
                if (index < normalized.Length && normalized[index] != '\t' && normalized[index] != '\n') continue;
                if (index > segmentStart) {
                    OfficeXmlNode value = run.Append(run.CreateElement(W, "t"));
                    value.SetInnerText(normalized.Substring(segmentStart, index - segmentStart));
                    value.SetAttribute(WordXml.Xml, "space", "preserve");
                }
                if (index < normalized.Length) run.Append(run.CreateElement(W, normalized[index] == '\t' ? "tab" : "br"));
                segmentStart = index + 1;
            }
            elements.Add(run);
            return elements;
        }

        private void ApplyEdit(List<OfficeXmlNode> content, bool stripHyperlinkStyle) {
            BeginEdit();
            OfficeXmlNode first = _startParagraph;
            OfficeXmlNode last = _endParagraph;
            int start = _start;
            int end = _end;
            int suffixLength = WordTextMap.Build(last).Text.Length - end;
            List<OfficeXmlNode> removedParagraphs;

            OfficeXmlNode placeholder = first.CreateElement(W, "r");
            if (IsEmpty) {
                if (_start < WordTextMap.Build(first).Text.Length) SplitAt(first, _start);
                placeholder = InsertAtPoint(placeholder);
                removedParagraphs = new List<OfficeXmlNode>();
            } else {
                SplitBoundaries();
                EditPlan plan = PlanEdit();
                removedParagraphs = plan.RemovedParagraphs;
                placeholder = !plan.StartNode.IsNone
                    ? plan.StartNode.Parent.InsertBefore(placeholder, plan.StartNode)
                    : first.Append(placeholder);

                var touched = new HashSet<OfficeXmlNode>();
                var touchedOrder = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode marker in plan.BlockMarkers.Concat(plan.Preserved)) {
                    if (!marker.Parent.IsNone && touched.Add(marker.Parent)) touchedOrder.Add(marker.Parent);
                    marker.Remove();
                    placeholder.Parent.InsertBefore(marker, placeholder);
                }
                foreach (OfficeXmlNode element in plan.Removed) {
                    if (element.Parent.IsNone) continue;
                    if (touched.Add(element.Parent)) touchedOrder.Add(element.Parent);
                    element.Remove();
                }

                if (removedParagraphs.Count > 0) {
                    var tail = last.Elements().Where(child => !child.IsModel("pPr")).ToList();
                    foreach (OfficeXmlNode element in tail) {
                        element.Remove();
                        first.Append(element);
                    }
                    foreach (OfficeXmlNode paragraph in removedParagraphs) paragraph.Remove();
                }

                foreach (OfficeXmlNode container in touchedOrder) RemoveIfEmpty(container);
            }

            bool placeholderInHyperlink = IsInside(placeholder, "hyperlink");
            foreach (OfficeXmlNode element in content) {
                if (stripHyperlinkStyle && !placeholderInHyperlink && element.IsModel("r")) {
                    OfficeXmlNode style = element.ModelChild("rPr").ModelChild("rStyle");
                    if (style.WVal() == "Hyperlink") style.Remove();
                }
                placeholder.Parent.InsertBefore(element, placeholder);
            }
            placeholder.Remove();

            int insertedLength = WordTextMap.Build(first).Text.Length - start - suffixLength;
            _document.AddRangeEdit(new WordRangeEdit(_document, first, start, last, end, insertedLength, removedParagraphs));
            _startParagraph = first;
            _endParagraph = first;
            _end = start + insertedLength;
            _version = _document.RangeEdits.Count;
        }

        private static void RemoveIfEmpty(OfficeXmlNode container) {
            while (container.IsModel("hyperlink") || IsInlineWrapper(container)) {
                if (container.Elements().Any(child => !IsInlineWrapperProperties(child))) return;
                OfficeXmlNode parent = container.Parent;
                container.Remove();
                if (parent.IsNone) return;
                container = parent;
            }
        }
    }

    /// <summary>A text replacement made through a <see cref="WordRange"/>, used to move other ranges of the document.</summary>
    internal sealed class WordRangeEdit {
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _startParagraph;
        private readonly int _start;
        private readonly OfficeXmlNode _endParagraph;
        private readonly int _end;
        private readonly int _insertedLength;
        private readonly List<OfficeXmlNode> _removedParagraphs;

        internal WordRangeEdit(WordDocument document, OfficeXmlNode startParagraph, int start, OfficeXmlNode endParagraph, int end,
            int insertedLength, List<OfficeXmlNode> removedParagraphs) {
            _document = document;
            _startParagraph = startParagraph;
            _start = start;
            _endParagraph = endParagraph;
            _end = end;
            _insertedLength = insertedLength;
            _removedParagraphs = removedParagraphs;
        }

        /// <summary>The paragraphs whose positions the edit moves or removes.</summary>
        internal IEnumerable<OfficeXmlNode> Paragraphs => new[] { _startParagraph, _endParagraph }.Concat(_removedParagraphs).Distinct();

        /// <summary>Moves a position recorded before this edit. Returns <c>false</c> when the edit removed it.</summary>
        internal bool TryMap(ref OfficeXmlNode paragraph, ref int offset) {
            if (Same(paragraph, _startParagraph)) {
                if (offset <= _start) return true;
                if (_startParagraph != _endParagraph || offset < _end) return false;
                offset = offset - _end + _start + _insertedLength;
                return true;
            }
            if (Same(paragraph, _endParagraph)) {
                if (offset < _end) return false;
                paragraph = _startParagraph;
                offset = offset - _end + _start + _insertedLength;
                return true;
            }
            foreach (OfficeXmlNode removed in _removedParagraphs) {
                if (Same(paragraph, removed)) return false;
            }
            return true;
        }

        /// <summary>
        /// Whether two recorded paragraphs are the same one. The edit and the range may have read them before and after
        /// the paragraph moved; a paragraph the document no longer holds matches only itself.
        /// </summary>
        private bool Same(OfficeXmlNode first, OfficeXmlNode second) {
            if (first == second) return first.Exists;
            OfficeXmlNode resolved = _document.ReadRetainedNode(first);
            return resolved.Exists && resolved == _document.ReadRetainedNode(second);
        }
    }
}
