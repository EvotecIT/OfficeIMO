using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfDocumentSemanticEnricher {
    /// <summary>Finds which footnote each piece of marked content belongs to, as its body or as the mark that points to it.</summary>
    private static TaggedNoteIndex? BuildTaggedNoteIndex(
        PdfReadDocument document,
        TaggedStructureGraph? graph,
        IReadOnlyList<PdfUnderstandingPageResult> pages,
        PdfUnderstandingWorkBudget budget) {
        if (graph is null) return null;
        TaggedNoteIndex? index = null;
        int? previousNote = null, previousPage = null;
        PdfStructureElementInfo? ownerElement = null, previousElement = null;
        foreach (PdfStructureElementInfo note in FindNotesInOrder(graph, budget)) {
            int? lastPage = null;
            int owner = note.ObjectNumber;
            if (TryFindNoteReference(graph, note, budget, out List<PdfStructureElementInfo> reference)) {
                index ??= new TaggedNoteIndex();
                foreach (PdfStructureElementInfo element in reference) Collect(element, isBody: false);
                lastPage = null;
                Collect(note, isBody: true);
                ownerElement = note;
            } else {
                // A note that runs on to the next page is tagged again there without a mark. Any other note without a
                // known reference stays in the page text, and nothing after it can continue an earlier note.
                int? page = FindPageObject(graph, note) is int pageObject ? document.GetPageNumberForObject(pageObject, budget.CancellationToken) : null;
                if (!previousNote.HasValue || !page.HasValue || page != previousPage + 1 || StartsWithOwnMark(note)) {
                    previousNote = null;
                    continue;
                }
                owner = previousNote.Value;
                Collect(note, isBody: true);
            }
            previousNote = owner;
            previousElement = note;
            previousPage = lastPage ?? previousPage;

            void Collect(PdfStructureElementInfo root, bool isBody) =>
                Visit(root, (page, key) => {
                    lastPage = Math.Max(lastPage ?? 0, page);
                    index!.Add(page, key, owner, isBody);
                });
        }
        return index;

        // A note of its own prints its number or symbol first, or tags it as a label. A continued note can also start
        // with a number from its text, so a number is a mark only when it is set like one, when it follows the previous
        // note's number, or when the previous note ended its sentence.
        bool StartsWithOwnMark(PdfStructureElementInfo note) {
            List<PdfTextSpan> runs = NoteRuns(note, out bool labelled);
            if (labelled || runs.Count == 0) return true;
            string text = LeadingText(runs);
            bool smallerThanText = runs.Count > 1 && runs[0].FontSize < runs[1].FontSize * 0.9D;
            if (char.IsLetter(text[0]) || text[0] is '"' or '\'' or '\u201C' or '\u2018' or '\u00AB') {
                if (text.Length > 1 && text[1] is ')' or '.') return true;
                // A letter alone is a mark, or the first word of text that is drawn word by word.
                return text.TrimEnd().Length == 1 && (runs.Count == 1 || smallerThanText || PreviousNoteEndedItsSentence());
            }

            if (!TryReadLeadingNumber(text, out int number, out int length)) return true;
            if (length < text.Length && text[length] is ')' or '.') return true;
            if (string.IsNullOrWhiteSpace(text.Substring(length)) && smallerThanText) return true;
            if (TryReadLeadingNumber(NoteRuns(ownerElement!, out _).FirstOrDefault()?.Text.TrimStart(), out int ownerNumber, out _) &&
                number == ownerNumber + 1) return true;
            return PreviousNoteEndedItsSentence();

            bool PreviousNoteEndedItsSentence() =>
                NoteRuns(previousElement!, out _).LastOrDefault() is { } last && ContentStructureExtractor.EndsWithSentenceTerminal(last.Text.TrimEnd());
        }

        // The first word can be drawn in pieces; pieces of one size that touch on one line belong together.
        static string LeadingText(List<PdfTextSpan> runs) {
            string text = runs[0].Text.TrimStart();
            for (int index = 1; index < runs.Count && text.Length < 12; index++) {
                PdfTextSpan previous = runs[index - 1], next = runs[index];
                double tolerance = previous.FontSize * 0.1D;
                if (Math.Abs(next.FontSize - previous.FontSize) > tolerance || Math.Abs(next.Y - previous.Y) > tolerance ||
                    Math.Abs(next.X - previous.X - previous.Advance) > tolerance) break;
                text += next.Text;
            }
            return text;
        }

        static bool TryReadLeadingNumber(string? text, out int number, out int length) {
            number = length = 0;
            while (length < text?.Length && text[length] is >= '0' and <= '9') {
                // Longer digit groups are not note numbers; the value only has to differ from one.
                if (length < 9) number = number * 10 + (text[length] - '0');
                length++;
            }

            return length > 0;
        }

        List<PdfTextSpan> NoteRuns(PdfStructureElementInfo note, out bool labelled) {
            var keys = new Dictionary<int, HashSet<MarkedContentKey>>();
            bool foundLabel = false;
            Visit(note, (page, key) => {
                if (!keys.TryGetValue(page, out HashSet<MarkedContentKey>? onPage)) keys.Add(page, onPage = new HashSet<MarkedContentKey>());
                onPage.Add(key);
            }, element => foundLabel |= HasResolvedRole(graph.Tagged, element, "Lbl"));
            labelled = foundLabel;
            var runs = new List<PdfTextSpan>();
            foreach (PdfUnderstandingPageResult page in pages) {
                if (!keys.TryGetValue(page.PageNumber, out HashSet<MarkedContentKey>? onPage)) continue;
                PdfReadPage readPage = document.Pages[page.PageNumber - 1];
                foreach (PdfTextSpan run in page.DecodedRuns) {
                    budget.Consume();
                    if (!run.MarkedContentId.HasValue || string.IsNullOrWhiteSpace(run.Text)) continue;
                    var key = new MarkedContentKey(run.ContentStreamObjectNumber, run.MarkedContentId.Value);
                    if (onPage.Contains(key) || key.ContentStreamObjectNumber.HasValue && readPage.IsPageContentStreamObjectNumber(key.ContentStreamObjectNumber) &&
                        onPage.Contains(new MarkedContentKey(null, key.MarkedContentId))) runs.Add(run);
                }
            }
            return runs;
        }

        void Visit(PdfStructureElementInfo root, Action<int, MarkedContentKey> found, Action<PdfStructureElementInfo>? entered = null) {
            var pending = new Stack<PdfStructureElementInfo>();
            var visited = new HashSet<int>();
            pending.Push(root);
            while (pending.Count > 0) {
                budget.Consume();
                PdfStructureElementInfo element = pending.Pop();
                if (!visited.Add(element.ObjectNumber)) continue;
                entered?.Invoke(element);
                foreach (PdfMarkedContentReference content in element.MarkedContentReferences) {
                    budget.Consume();
                    int? pageObject = content.PageObjectNumber ?? FindPageObject(graph, element);
                    int? page = pageObject.HasValue ? document.GetPageNumberForObject(pageObject.Value, budget.CancellationToken) : null;
                    if (page.HasValue) found(page.Value, new MarkedContentKey(content.ContentStreamObjectNumber, content.MarkedContentId));
                }
                foreach (int childNumber in element.ChildElementObjectNumbers) {
                    if (TryGetReciprocalChild(graph, element, childNumber, out PdfStructureElementInfo? child)) pending.Push(child!);
                }
            }
        }
    }

    private static List<PdfStructureElementInfo> FindNotesInOrder(TaggedStructureGraph graph, PdfUnderstandingWorkBudget budget) {
        var notes = new List<PdfStructureElementInfo>();
        if (!graph.Tagged.StructureElements.Any(element => IsNote(graph, element))) return notes;
        var visited = new HashSet<int>();
        var pending = new Stack<PdfStructureElementInfo>();
        for (int index = graph.Tagged.StructureElements.Count - 1; index >= 0; index--) {
            budget.Consume();
            PdfStructureElementInfo element = graph.Tagged.StructureElements[index];
            bool isRoot = element.ParentObjectNumber is not int parent || !graph.StructuresByObject.ContainsKey(parent);
            if (isRoot && graph.ReachableObjectNumbers.Contains(element.ObjectNumber)) pending.Push(element);
        }
        while (pending.Count > 0) {
            budget.Consume();
            PdfStructureElementInfo element = pending.Pop();
            if (!visited.Add(element.ObjectNumber)) continue;
            if (IsNote(graph, element)) notes.Add(element);
            for (int index = element.ChildElementObjectNumbers.Count - 1; index >= 0; index--) {
                if (TryGetReciprocalChild(graph, element, element.ChildElementObjectNumbers[index], out PdfStructureElementInfo? child)) pending.Push(child!);
            }
        }
        return notes;
    }

    private static bool IsNote(TaggedStructureGraph graph, PdfStructureElementInfo element) =>
        HasResolvedRole(graph.Tagged, element, "Note") || HasResolvedRole(graph.Tagged, element, "FENote");

    private static int? FindPageObject(TaggedStructureGraph graph, PdfStructureElementInfo element) {
        PdfStructureElementInfo? current = element;
        for (int depth = 0; current is not null && depth < 64; depth++) {
            if (current.PageObjectNumber.HasValue) return current.PageObjectNumber;
            current = current.ParentObjectNumber is int parent && graph.StructuresByObject.TryGetValue(parent, out PdfStructureElementInfo? found) ? found : null;
        }
        return null;
    }

    // The mark is either inside the link or reference element that also holds the note, or is the reference
    // element just before it.
    private static bool TryFindNoteReference(
        TaggedStructureGraph graph,
        PdfStructureElementInfo note,
        PdfUnderstandingWorkBudget budget,
        out List<PdfStructureElementInfo> reference) {
        reference = new List<PdfStructureElementInfo>();
        if (note.ParentObjectNumber is not int parentNumber ||
            !graph.StructuresByObject.TryGetValue(parentNumber, out PdfStructureElementInfo? parent)) return false;
        int position = IndexOfChild(parent.ChildElementObjectNumbers, note.ObjectNumber);
        if (position < 1) return false;
        budget.Consume(position);
        bool holdsMark = HasResolvedRole(graph.Tagged, parent, "Link") || HasResolvedRole(graph.Tagged, parent, "Reference");
        for (int index = holdsMark ? 0 : position - 1; index < position; index++) {
            if (!TryGetReciprocalChild(graph, parent, parent.ChildElementObjectNumbers[index], out PdfStructureElementInfo? sibling)) continue;
            if (IsNote(graph, sibling!)) continue;
            if (holdsMark || HasResolvedRole(graph.Tagged, sibling!, "Reference") || HasResolvedRole(graph.Tagged, sibling!, "Link")) reference.Add(sibling!);
        }
        return reference.Count > 0;
    }

    private static PdfTaggedNoteSource[] BuildTaggedNoteSources(
        PdfReadPage readPage,
        PdfUnderstandingPageResult page,
        TaggedNoteIndex? index,
        PdfUnderstandingWorkBudget budget) {
        if (index is null || !index.HasPage(page.PageNumber)) return Array.Empty<PdfTaggedNoteSource>();
        var notes = new Dictionary<int, PdfTaggedNoteSource>();
        foreach (PdfTextSpan run in page.DecodedRuns) {
            budget.Consume();
            if (!run.MarkedContentId.HasValue ||
                index.Find(page.PageNumber, readPage, new MarkedContentKey(run.ContentStreamObjectNumber, run.MarkedContentId.Value)) is not { } owner) continue;
            if (!notes.TryGetValue(owner.Note, out PdfTaggedNoteSource? note)) {
                note = new PdfTaggedNoteSource(owner.Note);
                notes.Add(owner.Note, note);
            }
            (owner.IsBody ? note.BodyRuns : note.ReferenceRuns).Add(run);
        }
        return notes.Values.ToArray();
    }

    private readonly record struct TaggedNoteContent(int Note, bool IsBody);

    private sealed class TaggedNoteIndex {
        private readonly Dictionary<int, Dictionary<MarkedContentKey, TaggedNoteContent>> _pages = new();

        internal bool HasPage(int pageNumber) => _pages.ContainsKey(pageNumber);

        internal void Add(int pageNumber, MarkedContentKey key, int note, bool isBody) {
            if (!_pages.TryGetValue(pageNumber, out Dictionary<MarkedContentKey, TaggedNoteContent>? page)) {
                page = new Dictionary<MarkedContentKey, TaggedNoteContent>();
                _pages.Add(pageNumber, page);
            }
            page[key] = new TaggedNoteContent(note, isBody);
        }

        internal TaggedNoteContent? Find(int pageNumber, PdfReadPage readPage, MarkedContentKey key) {
            Dictionary<MarkedContentKey, TaggedNoteContent> page = _pages[pageNumber];
            if (page.TryGetValue(key, out TaggedNoteContent exact)) return exact;
            return key.ContentStreamObjectNumber.HasValue && readPage.IsPageContentStreamObjectNumber(key.ContentStreamObjectNumber) &&
                page.TryGetValue(new MarkedContentKey(null, key.MarkedContentId), out TaggedNoteContent unscoped) ? unscoped : null;
        }
    }
}

/// <summary>A mark inside a run of the text, as in "costs*".</summary>
internal sealed class PdfNoteReferencePart {
    internal PdfNoteReferencePart(PdfTextSpan run, int start, int length) {
        Run = run;
        Start = start;
        Length = length;
    }

    internal PdfTextSpan Run { get; }
    internal int Start { get; }
    internal int Length { get; }

    /// <summary>Finds the mark in the text of a line, where the run was found from one position to another and spaces can differ.</summary>
    internal bool TryLocate(string text, int from, int to, out int start, out int end) {
        start = end = -1;
        int target = from;
        for (int source = 0; source < Start + Length; source++) {
            if (char.IsWhiteSpace(Run.Text[source])) continue;
            while (target < to && char.IsWhiteSpace(text[target])) target++;
            if (target >= to) return false;
            if (source >= Start && start < 0) start = target;
            end = ++target;
        }
        return start >= 0;
    }
}

/// <summary>One footnote and the runs of its mark and body on one page.</summary>
internal sealed class PdfTaggedNoteSource {
    internal PdfTaggedNoteSource(int objectNumber) => ObjectNumber = objectNumber;

    /// <summary>Structure element of the note, the same on every page the note continues on.</summary>
    internal int ObjectNumber { get; }
    /// <summary>The mark as the text or the note prints it, when the note was read from the page.</summary>
    internal string? Mark { get; set; }
    /// <summary>The runs of the marks in the text; a note can have several marks.</summary>
    internal HashSet<PdfTextSpan> ReferenceRuns { get; } = new();
    /// <summary>The marks in the text that have no run of their own.</summary>
    internal List<PdfNoteReferencePart> ReferenceParts { get; } = new();
    internal HashSet<PdfTextSpan> BodyRuns { get; } = new();

    /// <summary>Returns the mark of the note, or nothing when this page only holds the rest of its text.</summary>
    internal string FindMark() => Mark ?? string.Concat(ReferenceRuns.OrderBy(static span => span.X).Select(static span => span.Text)).Trim();

    /// <summary>Tells whether most letters of a line are right-to-left; a wrapped line can start with a Latin word.</summary>
    internal static bool ReadsRightToLeft(PdfLogicalTextBlock line) {
        int letters = line.Text.Count(char.IsLetter);
        return line.Text.Count(static character => char.IsLetter(character) && OfficeTextElements.IsRightToLeftScalar(character)) * 2 > letters;
    }

    /// <summary>Tells whether a run is read before a mark that stands on its line as text of its own.</summary>
    internal static bool ReadsBefore(PdfTextSpan span, PdfLogicalTextBlock mark, bool rightToLeft) {
        double center = span.X + span.Advance * 0.5D;
        return rightToLeft ? center > mark.XEnd : center < mark.XStart;
    }

    /// <summary>
    /// Finds a mark in a line of a text that reads from right to left. The runs of such a line can hold their letters in the
    /// order they are painted, so the mark is found by the number of characters that are read before it.
    /// </summary>
    internal static bool TryLocateMark(IReadOnlyList<PdfLogicalTextBlock> lines, PdfLogicalTextBlock line, IReadOnlyCollection<PdfTextSpan> mark, out int start, out int end) {
        start = end = -1;
        if (!lines.Any(ReadsRightToLeft)) return false;
        string text = line.Text, value = string.Concat(mark.OrderBy(static span => span.X).Select(static span => span.Text)).Trim();
        double center = mark.Average(static span => span.X + span.Advance * 0.5D);
        int before = 0, all = 0;
        foreach (PdfTextSpan span in line.Spans) {
            int length = CountCharacters(span.Text, span.Text.Length);
            all += length;
            if (!mark.Contains(span) && span.X + span.Advance * 0.5D > center) before += length;
        }
        // Joined letters can be read as more characters than their run holds.
        int nearest = 2 + Math.Abs(all - CountCharacters(text, text.Length));
        for (int index = value.Length == 0 ? -1 : text.IndexOf(value, StringComparison.Ordinal); index >= 0; index = text.IndexOf(value, index + 1, StringComparison.Ordinal)) {
            int after = index + value.Length;
            if (char.IsDigit(value[0]) && index > 0 && char.IsDigit(text[index - 1]) ||
                char.IsDigit(value[value.Length - 1]) && after < text.Length && char.IsDigit(text[after])) continue;
            int distance = Math.Abs(CountCharacters(text, index) - before);
            if (distance >= nearest) continue;
            nearest = distance;
            start = index;
            end = after;
        }
        return start >= 0;

        static int CountCharacters(string value, int length) {
            int count = 0;
            for (int index = 0; index < length; index++) {
                if (!char.IsWhiteSpace(value[index])) count++;
            }
            return count;
        }
    }

    /// <summary>Returns where the text of a note starts after its printed mark, or 0 when the text does not start with the mark.</summary>
    internal static int FindLabelEnd(string text, IReadOnlyList<PdfLogicalTextBlock> lines, string mark) {
        int end = text.Length - text.TrimStart().Length;
        // A note can print its mark in brackets, also when the text above does not.
        if (end < text.Length && text[end] is '(' or '[' && mark[0] != text[end]) {
            int close = text.IndexOf(text[end] == '(' ? ')' : ']', end);
            if (close > 0 && text.Substring(end + 1, close - end - 1).Trim() == mark) {
                end = close + 1;
                while (end < text.Length && char.IsWhiteSpace(text[end])) end++;
                return end;
            }
        }
        if (string.CompareOrdinal(text, end, mark, 0, mark.Length) != 0) return 0;
        end += mark.Length;
        bool hasSuffix = end < text.Length && (text[end] == ')' ||
            text[end] == '.' && !(end + 1 < text.Length && char.IsDigit(text[end + 1])));
        // "1999", "1.5" and "1-2" also start with "1", so there the page has to show that the mark is a label.
        if (char.IsLetterOrDigit(mark[mark.Length - 1]) && end < text.Length && !char.IsWhiteSpace(text[end]) && !hasSuffix &&
            !StartsWithLabel(lines, mark)) return 0;
        // Punctuation after a space belongs to the text, as in "1 .NET".
        if (hasSuffix) end++;
        while (end < text.Length && char.IsWhiteSpace(text[end])) end++;
        return end;
    }

    /// <summary>
    /// Tells whether the note prints its mark as a label right against its text: raised, smaller or with a gap. A run that
    /// ends after the mark is not enough, since it can also be the first digit of "1999".
    /// </summary>
    private static bool StartsWithLabel(IReadOnlyList<PdfLogicalTextBlock> lines, string mark) {
        PdfTextSpan[] spans = lines[0].Spans.Where(static span => !string.IsNullOrWhiteSpace(span.Text)).Take(2).ToArray();
        if (spans.Length == 0 || spans[0].Text.Trim() != mark) return false;
        if (spans.Length == 1) return true;
        PdfTextSpan label = spans[0], text = spans[1];
        double gap = Math.Max(text.X - label.X - label.Advance, label.X - text.X - text.Advance);
        return label.FontSize < text.FontSize * 0.9D || Math.Abs(label.Y - text.Y) > text.FontSize * 0.1D || gap > text.FontSize * 0.1D;
    }
}
