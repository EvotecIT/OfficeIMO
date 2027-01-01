namespace OfficeIMO.Pdf;

/// <summary>A footnote in the items an export writes: those of its body and the places of its marks in the text of others.</summary>
internal sealed class PdfPlacedNote<T> where T : class {
    private PdfPlacedNote() { }

    internal string Mark { get; private set; } = string.Empty;
    /// <summary>The items that hold the text of the note and nothing else.</summary>
    internal List<(int Page, T Item, string Text)> Body { get; } = new();
    /// <summary>The same items again, from a page that is selected more than once. They leave the page and are not written.</summary>
    internal List<T> RepeatedBody { get; } = new();
    /// <summary>The items that hold only a mark, which belongs in the text beside it.</summary>
    internal List<T> SeparateMarks { get; } = new();
    /// <summary>Where the marks stand in the text of other items.</summary>
    internal List<(T Item, int Start, int End)> References { get; } = new();
    private bool IsUnsupported { get; set; }
    private readonly Dictionary<int, int> _pageIndexes = new();

    /// <summary>The body can leave the page and every place that refers to it is known.</summary>
    internal bool IsComplete => !IsUnsupported && Mark.Length > 0 && References.Count > 0 && Body.Exists(entry => entry.Text.Trim() != Mark);

    /// <summary>Adds what one page holds of its notes. Notes with a table, a list or other text in their body stay in the page text.</summary>
    internal static void Collect(PdfLogicalPage page, int pageIndex,
        IEnumerable<(T Item, string Text, IReadOnlyList<PdfLogicalTextBlock> Lines, bool IsListItem)> items, Dictionary<int, PdfPlacedNote<T>> notes) {
        var bodies = new Dictionary<PdfTextSpan, PdfPlacedNote<T>>();
        var marks = new Dictionary<PdfTextSpan, PdfPlacedNote<T>>();
        var references = new List<(PdfPlacedNote<T> Note, PdfNoteReference Reference)>();
        foreach (PdfTaggedNoteSource source in page.Analysis.TaggedNotes) {
            if (!notes.TryGetValue(source.ObjectNumber, out PdfPlacedNote<T>? note)) notes.Add(source.ObjectNumber, note = new PdfPlacedNote<T>());
            if (source.FindMark() is { Length: > 0 } mark) note.Mark = mark;
            foreach (PdfTextSpan span in source.BodyRuns) bodies[span] = note;
            foreach (PdfNoteReference reference in source.References) {
                references.Add((note, reference));
                // A run that also holds other text is text.
                if (!reference.IsWhole) continue;
                foreach ((PdfTextSpan run, _, _) in reference.Pieces) marks[run] = note;
            }
        }
        foreach (PdfLogicalTextBlock block in page.TextBlocks) {
            if (!block.IsTableContent && block.Kind != PdfLogicalElementKind.ListItem) continue;
            foreach (PdfTextSpan span in block.Spans) {
                if (bodies.TryGetValue(span, out PdfPlacedNote<T>? note)) note.IsUnsupported = true;
            }
        }

        var text = new List<(T Item, string Text, IReadOnlyList<PdfLogicalTextBlock> Lines)>();
        var itemByRun = new Dictionary<PdfTextSpan, int>();
        var separate = new List<(PdfPlacedNote<T> Note, T Item, PdfLogicalTextBlock Line)>();
        foreach ((T item, string value, IReadOnlyList<PdfLogicalTextBlock> lines, bool isListItem) in items) {
            var bodyOf = new HashSet<PdfPlacedNote<T>>();
            var markOf = new HashSet<PdfPlacedNote<T>>();
            bool hasOtherText = false;
            foreach (PdfTextSpan span in lines.SelectMany(static line => line.Spans)) {
                if (string.IsNullOrWhiteSpace(span.Text)) continue;
                if (marks.TryGetValue(span, out PdfPlacedNote<T>? marked)) markOf.Add(marked);
                else if (bodies.TryGetValue(span, out PdfPlacedNote<T>? owner)) bodyOf.Add(owner);
                else hasOtherText = true;
            }
            if (!hasOtherText && bodyOf.Count == 1 && markOf.Count == 0) {
                PdfPlacedNote<T> note = bodyOf.First();
                if (!note._pageIndexes.TryGetValue(page.PageNumber, out int firstIndex)) note._pageIndexes.Add(page.PageNumber, firstIndex = pageIndex);
                if (firstIndex == pageIndex) note.Body.Add((pageIndex, item, value));
                else note.RepeatedBody.Add(item);
                continue;
            }
            if (!hasOtherText && bodyOf.Count == 0 && markOf.Count == 1 && !isListItem) {
                separate.Add((markOf.First(), item, lines[0]));
                continue;
            }
            foreach (PdfPlacedNote<T> note in bodyOf) note.IsUnsupported = true;
            foreach (PdfTextSpan span in lines.SelectMany(static line => line.Spans)) {
                if (!itemByRun.ContainsKey(span)) itemByRun.Add(span, text.Count);
            }
            text.Add((item, value, lines));
        }

        var alignments = new Dictionary<int, List<PdfTextRunAlignment.AlignedSpan>>();
        foreach ((PdfPlacedNote<T> note, PdfNoteReference reference) in references) {
            foreach ((PdfTextSpan run, _, _) in reference.Pieces) {
                if (!itemByRun.TryGetValue(run, out int index)) continue;
                if (reference.TryLocate(text[index].Text, text[index].Lines, Align(index), out int start, out int end)) note.References.Add((text[index].Item, start, end));
                break;
            }
        }

        // A raised mark often reads as a line of its own; it belongs where it stands on the line beside it.
        foreach ((PdfPlacedNote<T> note, T item, PdfLogicalTextBlock mark) in separate) {
            (int Index, PdfLogicalTextBlock Line)? best = null;
            double bestDistance = double.MaxValue;
            for (int index = 0; index < text.Count; index++) {
                foreach (PdfLogicalTextBlock line in text[index].Lines) {
                    double distance = Math.Abs(line.BaselineY - mark.BaselineY);
                    if (distance > line.FontSize * 0.8D || distance >= bestDistance ||
                        mark.XEnd < line.XStart - line.FontSize || mark.XStart > line.XEnd + line.FontSize) continue;
                    best = (index, line);
                    bestDistance = distance;
                }
            }
            // A mark without a place in the text stays where it is.
            if (best is not { } target || !PdfNoteReference.TryPlace(mark, target.Line, Align(target.Index), out int offset)) continue;
            note.References.Add((text[target.Index].Item, offset, offset));
            note.SeparateMarks.Add(item);
        }

        List<PdfTextRunAlignment.AlignedSpan> Align(int index) {
            if (!alignments.TryGetValue(index, out List<PdfTextRunAlignment.AlignedSpan>? aligned)) {
                alignments.Add(index, aligned = PdfTextRunAlignment.AlignRuns(text[index].Text, text[index].Lines));
            }
            return aligned;
        }
    }
}
