using System.Globalization;

namespace OfficeIMO.Pdf;

public static partial class PdfLogicalMarkdownExtensions {
    /// <summary>
    /// Writes tagged footnotes as Markdown footnotes: the printed mark becomes a <c>[^1]</c> reference and the body leaves
    /// the page text for a definition after the last page it is printed on. A note whose mark is not found in the text, or
    /// whose body holds a table or list, stays in the page text.
    /// </summary>
    private sealed class MarkdownFootnotes {
        private readonly Dictionary<(int Page, PdfLogicalReadingOrderKind Kind, int Source), Item> _items = new();
        private readonly List<Note> _notes = new();
        private readonly Dictionary<int, IReadOnlyList<PdfLogicalReadingOrderItem>> _readingOrder = new();
        private readonly Dictionary<int, List<Note>> _notesByLastPage = new();

        private sealed class Note {
            internal string Mark = string.Empty;
            internal string Label = string.Empty;
            internal bool Unsupported;
            internal Item? Lead;
            internal readonly List<Item> Body = new();
            internal readonly List<Item> SeparateMarks = new();
            internal readonly List<(Item Item, int Start, int End)> References = new();
            internal readonly StringBuilder Definition = new();
            internal string LastText = string.Empty;
            internal int LastPage = -1;
        }

        private sealed class Item {
            internal Item(int page, int pageNumber, string text, IReadOnlyList<PdfLogicalTextBlock> lines) {
                Page = page;
                PageNumber = pageNumber;
                Text = text;
                Lines = lines;
            }
            internal int Page { get; }
            internal int PageNumber { get; }
            internal string Text { get; }
            internal IReadOnlyList<PdfLogicalTextBlock> Lines { get; }
            internal Note? BodyOf;
            internal bool IsSeparateMark;
            internal List<InlineReplacement>? References;
        }

        /// <param name="pages">Pages rendered together.</param>
        /// <param name="pageLabels">Whether labels carry the page number, so separately rendered pages can be joined.</param>
        internal static MarkdownFootnotes? Create(IReadOnlyList<PdfLogicalPage> pages, bool pageLabels) {
            if (!pages.Any(static page => page.Analysis.TaggedNotes.Count > 0)) return null;
            var result = new MarkdownFootnotes();
            var notes = new Dictionary<int, Note>();
            for (int index = 0; index < pages.Count; index++) {
                PdfLogicalPage page = pages[index];
                if (page.Analysis.TaggedNotes.Count == 0) continue;
                var owners = new Dictionary<PdfTextSpan, (Note Note, bool IsBody)>();
                var parts = new List<(Note Note, PdfNoteReferencePart Part)>();
                foreach (PdfTaggedNoteSource tagged in page.Analysis.TaggedNotes) {
                    if (!notes.TryGetValue(tagged.ObjectNumber, out Note? note)) notes.Add(tagged.ObjectNumber, note = new Note());
                    foreach (PdfTextSpan span in tagged.BodyRuns) owners[span] = (note, true);
                    foreach (PdfTextSpan span in tagged.ReferenceRuns) owners[span] = (note, false);
                    if (tagged.FindMark() is { Length: > 0 } mark) note.Mark = mark;
                    foreach (PdfNoteReferencePart part in tagged.ReferenceParts) parts.Add((note, part));
                }
                result.Collect(page, index, owners, parts);
            }

            foreach (Note note in notes.Values) {
                if (note.Unsupported || note.Mark.Length == 0 || note.References.Count == 0 ||
                    !note.Body.Any(item => item.Text.Trim() != note.Mark)) continue;
                result._notes.Add(note);
                foreach (Item item in note.Body) item.BodyOf = note;
                // The printed mark is on the first page of the note, whatever order the pages are selected in.
                note.Lead = note.Body.OrderBy(static item => item.PageNumber).First();
                foreach (Item item in note.SeparateMarks) item.IsSeparateMark = true;
            }
            if (result._notes.Count == 0) return null;
            result.PlaceReferences(pageLabels);
            foreach (Note note in result._notes.OrderBy(static note => note.Label.Length).ThenBy(static note => note.Label, StringComparer.Ordinal)) {
                int lastPage = note.Body.Max(static item => item.Page);
                if (!result._notesByLastPage.TryGetValue(lastPage, out List<Note>? ending)) result._notesByLastPage.Add(lastPage, ending = new List<Note>());
                ending.Add(note);
            }
            return result;
        }

        private void Collect(PdfLogicalPage page, int pageIndex, Dictionary<PdfTextSpan, (Note Note, bool IsBody)> owners,
            List<(Note Note, PdfNoteReferencePart Part)> parts) {
            foreach (PdfLogicalTextBlock block in page.TextBlocks) {
                if (!block.IsTableContent && block.Kind != PdfLogicalElementKind.ListItem) continue;
                foreach (PdfTextSpan span in block.Spans) {
                    if (owners.TryGetValue(span, out (Note Note, bool IsBody) owner) && owner.IsBody) owner.Note.Unsupported = true;
                }
            }

            var text = new List<Item>();
            var separateMarks = new List<(Note Note, Item Item)>();
            IReadOnlyList<PdfLogicalReadingOrderItem> readingOrder = PdfLogicalReadingOrderAnalysis.Analyze(page, PdfLogicalReadingOrderScope.PageContent);
            _readingOrder[pageIndex] = readingOrder;
            foreach (PdfLogicalReadingOrderItem source in readingOrder) {
                Item? item = source.Kind switch {
                    PdfLogicalReadingOrderKind.Heading => Create(page.Headings[source.SourceIndex].Text, page.Headings[source.SourceIndex].Lines),
                    PdfLogicalReadingOrderKind.Paragraph => Create(page.Paragraphs[source.SourceIndex].Text, page.Paragraphs[source.SourceIndex].Lines),
                    PdfLogicalReadingOrderKind.ListItem when !page.ListItems[source.SourceIndex].IsContentsEntry =>
                        Create(page.ListItems[source.SourceIndex].Text, page.ListItems[source.SourceIndex].Lines),
                    PdfLogicalReadingOrderKind.TextBlock => Create(page.TextBlocks[source.SourceIndex].Text, new[] { page.TextBlocks[source.SourceIndex] }),
                    _ => null
                };
                if (item is null) continue;
                _items[(pageIndex, source.Kind, source.SourceIndex)] = item;

                var found = new List<(Note Note, bool IsBody, PdfTextSpan Span, int Group)>();
                bool hasOtherText = false;
                // A note can have several marks in one text; the runs of one mark follow each other.
                int mark = 0;
                Note? previous = null;
                foreach (PdfTextSpan span in item.Lines.SelectMany(static line => line.Spans)) {
                    if (string.IsNullOrWhiteSpace(span.Text)) continue;
                    if (!owners.TryGetValue(span, out (Note Note, bool IsBody) owner)) {
                        hasOtherText = true;
                        previous = null;
                        continue;
                    }
                    if (previous != owner.Note) mark++;
                    previous = owner.Note;
                    found.Add((owner.Note, owner.IsBody, span, mark));
                }
                if (found.Count == 0) {
                    text.Add(item);
                } else if (!hasOtherText && found.All(entry => entry.IsBody && entry.Note == found[0].Note)) {
                    found[0].Note.Body.Add(item);
                } else if (!hasOtherText && source.Kind != PdfLogicalReadingOrderKind.ListItem &&
                    found.All(entry => !entry.IsBody && entry.Note == found[0].Note)) {
                    separateMarks.Add((found[0].Note, item));
                } else {
                    text.Add(item);
                    List<PdfLogicalMarkdownInlineLinks.AlignedSpan>? aligned = null;
                    foreach (var group in found.GroupBy(static entry => entry.Group)) {
                        Note owner = group.First().Note;
                        if (group.Any(static entry => entry.IsBody)) {
                            owner.Unsupported = true;
                            continue;
                        }
                        PdfTextSpan[] runs = group.Select(static entry => entry.Span).ToArray();
                        PdfLogicalTextBlock line = item.Lines.First(line => line.Spans.Contains(runs[0]));
                        if (PdfTaggedNoteSource.TryLocateMark(item.Lines, line, runs, out int start, out int end) && FindLine(item, line) is int lineStart) {
                            owner.References.Add((item, lineStart + start, lineStart + end));
                            continue;
                        }
                        aligned ??= PdfLogicalMarkdownInlineLinks.AlignRuns(item.Text, item.Lines);
                        int[] positions = aligned.Where(run => group.Any(entry => ReferenceEquals(entry.Span, run.Span)))
                            .SelectMany(static run => run.TextIndexes).Where(static position => position >= 0).ToArray();
                        // A mark that is not found as one piece of the text cannot be replaced there and stays text.
                        if (positions.Length == 0 || RemoveSpaces(item.Text.Substring(positions.Min(), positions.Max() + 1 - positions.Min())) !=
                            RemoveSpaces(string.Concat(group.Select(static entry => entry.Span.Text)))) continue;
                        owner.References.Add((item, positions.Min(), positions.Max() + 1));
                    }
                }
            }

            foreach ((Note note, PdfNoteReferencePart part) in parts) {
                if (text.Find(item => item.Lines.Any(line => line.Spans.Contains(part.Run))) is not { } item) continue;
                int[] positions = PdfLogicalMarkdownInlineLinks.AlignRuns(item.Text, item.Lines).Where(run => ReferenceEquals(run.Span, part.Run))
                    .SelectMany(run => run.TextIndexes.Skip(part.Start).Take(part.Length)).ToArray();
                if (positions.Length == part.Length && Array.TrueForAll(positions, static position => position >= 0)) note.References.Add((item, positions.Min(), positions.Max() + 1));
            }

            // A raised mark often reads as a line of its own; it belongs where it stands on the line beside it.
            var alignedItems = new Dictionary<Item, List<PdfLogicalMarkdownInlineLinks.AlignedSpan>>();
            foreach ((Note note, Item item) in separateMarks) {
                PdfLogicalTextBlock mark = item.Lines[0];
                (Item Item, PdfLogicalTextBlock Line)? best = null;
                double bestDistance = double.MaxValue;
                foreach (Item candidate in text) {
                    foreach (PdfLogicalTextBlock line in candidate.Lines) {
                        double distance = Math.Abs(line.BaselineY - mark.BaselineY);
                        if (distance > line.FontSize * 0.8D || distance >= bestDistance ||
                            mark.XEnd < line.XStart - line.FontSize || mark.XStart > line.XEnd + line.FontSize) continue;
                        best = (candidate, line);
                        bestDistance = distance;
                    }
                }
                if (best is not { } target) continue;
                if (!alignedItems.TryGetValue(target.Item, out List<PdfLogicalMarkdownInlineLinks.AlignedSpan>? aligned)) {
                    aligned = PdfLogicalMarkdownInlineLinks.AlignRuns(target.Item.Text, target.Item.Lines);
                    alignedItems.Add(target.Item, aligned);
                }
                PdfLogicalMarkdownInlineLinks.AlignedSpan[] onLine = aligned
                    .Where(run => target.Line.Spans.Contains(run.Span) && run.TextIndexes.Any(static position => position >= 0)).ToArray();
                if (onLine.Length == 0) continue;
                bool rightToLeft = PdfTaggedNoteSource.ReadsRightToLeft(target.Line);
                PdfLogicalMarkdownInlineLinks.AlignedSpan[] before = onLine
                    .Where(run => PdfTaggedNoteSource.ReadsBefore(run.Span, mark, rightToLeft)).ToArray();
                int offset = before.Length > 0 ? before.Max(static run => run.TextIndexes.Max()) + 1
                    : onLine.Min(static run => run.TextIndexes.Where(static position => position >= 0).Min());
                note.References.Add((target.Item, offset, offset));
                note.SeparateMarks.Add(item);
            }

            // Lines follow each other in the joined text; a hyphen at the end of one can be left out.
            static int? FindLine(Item item, PdfLogicalTextBlock line) {
                int cursor = 0;
                foreach (PdfLogicalTextBlock next in item.Lines) {
                    string value = next.Text.Trim();
                    if (!ReferenceEquals(next, line)) value = value.TrimEnd('-', '\u00AD', '\u2010');
                    int index = item.Text.IndexOf(value, cursor, StringComparison.Ordinal);
                    if (index < 0 || index > cursor + 3) return null;
                    if (ReferenceEquals(next, line)) return index - (next.Text.Length - next.Text.TrimStart().Length);
                    cursor = index + value.Length;
                }
                return null;
            }

            Item Create(string value, IReadOnlyList<PdfLogicalTextBlock> lines) => new(pageIndex, page.PageNumber, value, lines);
        }

        /// <summary>Numbers the notes in the order their marks are read.</summary>
        private void PlaceReferences(bool pageLabels) {
            Dictionary<Item, int> order = new();
            foreach (Item item in _items.Values) order.Add(item, order.Count);
            int number = 0;
            foreach (var reference in _notes.SelectMany(static note => note.References.Select(at => (Note: note, at.Item, at.Start, at.End)))
                .OrderBy(entry => order[entry.Item]).ThenBy(static entry => entry.Start)) {
                if (reference.Note.Label.Length == 0) {
                    number++;
                    reference.Note.Label = "[^" + (pageLabels ? reference.Item.PageNumber.ToString(CultureInfo.InvariantCulture) + "-" : string.Empty) +
                        number.ToString(CultureInfo.InvariantCulture) + "]";
                }
                string text = reference.Item.Text;
                int start = reference.Start, end = reference.End;
                // The space read between a word and its raised mark is the mark's own gap, not a word space.
                if (end > start && start > 0 && text[start - 1] == ' ' &&
                    (end == text.Length || text[end] == ' ' || char.IsPunctuation(text[end]))) start--;
                // Followed by "(" the reference would read as a link, and by ":" at the start of a line as a definition.
                bool escapeNext = end < text.Length && (text[end] == '(' || (start == 0 && text[end] == ':'));
                (reference.Item.References ??= new List<InlineReplacement>())
                    .Add(new InlineReplacement(start, end, reference.Note.Label, escapeNext));
            }
        }

        /// <summary>Returns the marks to replace in an item's text, or false when the item is part of a note and leaves the page.</summary>
        internal bool TryGetPageText(int pageIndex, PdfLogicalReadingOrderItem source, PdfLogicalMarkdownInlineLinks? inlineLinks,
            bool includeEmphasis, out List<InlineReplacement>? references) {
            references = null;
            if (!_items.TryGetValue((pageIndex, source.Kind, source.SourceIndex), out Item? item)) return true;
            references = item.References;
            if (item.IsSeparateMark) return false;
            if (item.BodyOf is not Note note) return true;

            string text = item.Text;
            bool started = note.Definition.Length > 0;
            // A page selected twice prints its notes twice; one definition is enough.
            if (note.Body.Any(other => other.Page < pageIndex && other.PageNumber == item.PageNumber)) return false;
            List<InlineReplacement>? cut = null;
            int markEnd = item == note.Lead ? PdfTaggedNoteSource.FindLabelEnd(text, item.Lines, note.Mark) : 0;
            if (markEnd > 0) cut = new List<InlineReplacement> { new(0, markEnd, string.Empty) };
            string markdown = RenderInline(text, item.Lines, inlineLinks, includeEmphasis: includeEmphasis, replacements: cut);
            if (markdown.Length == 0) return false;
            // A sentence broken by the page end is one paragraph; other paragraphs are indented to stay in the note.
            if (started) note.Definition.Append(note.LastPage != pageIndex && ContinuesSentence(note.LastText, text)
                ? " " : Environment.NewLine + Environment.NewLine + "    ");
            note.Definition.Append(markdown);
            note.LastText = text;
            note.LastPage = pageIndex;
            return false;
        }

        /// <summary>Adds the definitions of the notes whose last printed page is this one.</summary>
        internal void AppendDefinitions(MarkdownOutput output, int pageIndex) {
            if (!_notesByLastPage.TryGetValue(pageIndex, out List<Note>? notes)) return;
            foreach (Note note in notes) output.AppendBlock(note.Label + ": " + note.Definition);
        }

        /// <summary>The reading order found while the notes of the page were collected.</summary>
        internal IReadOnlyList<PdfLogicalReadingOrderItem>? GetReadingOrder(int pageIndex) =>
            _readingOrder.TryGetValue(pageIndex, out IReadOnlyList<PdfLogicalReadingOrderItem>? readingOrder) ? readingOrder : null;

        private static string RemoveSpaces(string text) => string.Concat(text.Where(static ch => !char.IsWhiteSpace(ch)));

        private static bool ContinuesSentence(string before, string after) {
            before = before.TrimEnd();
            after = after.TrimStart();
            return before.Length > 0 && after.Length > 0 && char.IsLower(after[0]) &&
                (char.IsLetterOrDigit(before[before.Length - 1]) || before[before.Length - 1] is ',' or '-' or ';');
        }
    }

    /// <summary>A range of source text written as other Markdown.</summary>
    private readonly record struct InlineReplacement(int Start, int End, string Markdown, bool EscapeNext = false);

    /// <summary>Writes each replacement once, when rendering reaches its place in the text.</summary>
    private sealed class ReplacementCursor {
        private readonly List<InlineReplacement> _replacements;
        private int _next;
        private int _replacedTo;
        private int _escapeAt = -1;

        internal ReplacementCursor(List<InlineReplacement> replacements) => _replacements = replacements;

        /// <summary>Writes the replacements that start at or before the position and tells whether its character is replaced.</summary>
        internal bool AppendUpTo(StringBuilder builder, int position) {
            while (_next < _replacements.Count && _replacements[_next].Start <= position) {
                builder.Append(_replacements[_next].Markdown);
                if (_replacements[_next].EscapeNext) _escapeAt = _replacements[_next].End;
                _replacedTo = Math.Max(_replacedTo, _replacements[_next++].End);
            }
            return position < _replacedTo;
        }

        /// <summary>Tells whether the character would make the replacement before it read as other markup.</summary>
        internal bool EscapesAt(int position) => position == _escapeAt;
    }

    /// <summary>Leaves emphasis off replaced text, so none is opened around nothing.</summary>
    private static void ClipEmphasis(List<(int Start, int End, string Marker)> emphasis, List<InlineReplacement> replacements) {
        foreach (InlineReplacement replacement in replacements) {
            for (int index = emphasis.Count - 1; index >= 0; index--) {
                (int start, int end, string marker) = emphasis[index];
                if (start >= replacement.Start && start < replacement.End) start = replacement.End;
                if (end > replacement.Start && end <= replacement.End) end = replacement.Start;
                if (end <= start) emphasis.RemoveAt(index);
                else emphasis[index] = (start, end, marker);
            }
        }
    }
}
