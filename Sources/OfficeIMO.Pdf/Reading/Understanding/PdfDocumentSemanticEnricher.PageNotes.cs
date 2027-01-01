using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Footnotes: those the tags link, and small text below the body that a raised mark in the body points to.</summary>
internal static partial class PdfDocumentSemanticEnricher {
    // Text of a note is at least this much smaller than the text that refers to it.
    private const double MaximumNoteSizeRatio = 0.965D;
    // Lines of notes keep one size, give or take the rounding of the producer.
    private const double NoteSizeTolerance = 0.06D;

    private static List<PdfTaggedNoteSource>?[] ApplyPageNoteEvidence(
        PdfReadDocument document,
        int[] pageNumbers,
        IReadOnlyList<PdfUnderstandingPageResult> pages,
        List<PdfUnderstandingSemanticElement>[] elements,
        IReadOnlyList<PdfUnderstandingTableCandidate>[] tableCandidates,
        TaggedNoteIndex? taggedNotes,
        TaggedContentRoleIndex? taggedRoles,
        PdfUnderstandingWorkBudget budget) {
        var sources = new List<PdfTaggedNoteSource>?[pages.Count];
        PageNoteBlock? previous = null, last = null;
        int noteNumber = 0;
        double bodySize = DominantTextSize(elements, budget);
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            budget.Consume();
            int pageNumber = pageNumbers[pageIndex];
            PdfReadPage readPage = document.Pages[pageNumber - 1];
            if (previous is not null && pageNumber != previous.PageNumber + 1) previous = null;
            PdfTaggedNoteSource[] linked = BuildTaggedNoteSources(readPage, pages[pageIndex], taggedNotes, budget);
            TaggedPageNotes tagged = linked.Length == 0 ? TaggedPageNotes.None
                : new TaggedPageNotes(linked, elements[pageIndex], pageNumber, readPage, taggedRoles, budget);
            var page = new NotePage(readPage, elements[pageIndex], tableCandidates[pageIndex], bodySize, budget);
            List<PageNoteBlock> blocks = readPage.RotationDegrees % 360 == 0 ? page.FindBlocks(previous, last) : new List<PageNoteBlock>();
            if (blocks.Count == 0) {
                if (page.HasText) previous = null;
                if (linked.Length == 0) continue;
            }

            tagged.KeepNotesWithTables(tableCandidates[pageIndex]);
            var found = new List<PdfTaggedNoteSource>(linked);
            var groups = new List<List<NoteParagraph>>();
            var written = new HashSet<PdfTaggedNoteSource>();
            foreach (PageNoteBlock block in blocks) {
                block.PageNumber = pageNumber;
                var group = new List<NoteParagraph>();
                foreach (PageNote note in block.Notes) {
                    // What the tags say about a note stands; only the notes they leave out are read from the page.
                    if (tagged.FindNote(note.Lines.Find(static line => !line.IsMark)!.Source) is { } own) {
                        note.Number = own.ObjectNumber;
                        if (!written.Add(own)) continue;
                        PdfUnderstandingLine[] marks = note.Lines.TakeWhile(line => line.IsMark && tagged.FindNote(line.Source) is null)
                            .Select(static line => line.Source).ToArray();
                        List<NoteParagraph> paragraphs = tagged.ReadParagraphs(own, marks);
                        if (paragraphs.Count > 0) own.BodyRuns.UnionWith(marks.SelectMany(static line => line.Words).SelectMany(static word => word.SourceRuns));
                        group.AddRange(paragraphs);
                        continue;
                    }
                    NoteLine[] lines = note.Lines.Where(line => tagged.FindNote(line.Source) is null).ToArray();
                    group.AddRange(SplitAtItems(lines, budget, note.Continues is null
                        ? new PdfInferenceEvidence("semantic-page-note", "Smaller text at the foot of the page starts with a mark that is raised in the text above.", 0.4D)
                        : new PdfInferenceEvidence("semantic-page-note-continued", "Smaller text at the foot of the page continues the last note of the page before.", 0.35D)));
                    if (note.Reference is { } mark && tagged.IsReference(mark.Runs ?? new List<PdfTextSpan> { mark.Part!.Value.Run })) note.Reference = null;
                    if (note.Continues is { } earlier) {
                        // Numbers below zero never name a structure element.
                        note.Number = earlier.Number;
                        if (note.Number == 0) continue;
                    } else if (note.Reference is null) {
                        continue;
                    } else {
                        note.Number = --noteNumber;
                    }
                    PdfTaggedNoteSource? source = found.Find(known => known.ObjectNumber == note.Number);
                    if (source is null) found.Add(source = new PdfTaggedNoteSource(note.Number));
                    if (note.Reference is { } first) {
                        source.Mark = first.Runs is null ? note.Label : string.Concat(first.Runs.OrderBy(static run => run.X).Select(static run => run.Text)).Trim();
                        foreach (NoteReference reference in note.MoreReferences.Prepend(first)) {
                            if (reference.Runs is { } runs) source.ReferenceRuns.UnionWith(runs);
                            else if (reference.Part is { } part) source.ReferenceParts.Add(new PdfNoteReferencePart(part.Run, part.Start, part.Length));
                        }
                    }
                    foreach (NoteLine line in lines) source.BodyRuns.UnionWith(line.Runs());
                }
                groups.Add(group);
            }
            foreach (PdfTaggedNoteSource own in linked) {
                if (written.Add(own)) groups.Add(tagged.ReadParagraphs(own, Array.Empty<PdfUnderstandingLine>()));
            }
            groups.RemoveAll(static group => group.Count == 0);
            if (groups.Count > 0) {
                elements[pageIndex] = page.WithNotes(elements[pageIndex], groups, blocks.Where(static block => block.Separator is not null)
                    .Select(static block => block.Separator!.Source));
                tableCandidates[pageIndex] = page.WithoutNoteTables(tableCandidates[pageIndex], groups);
            }
            if (found.Count > 0) sources[pageIndex] = found;
            if (blocks.Count > 0) previous = last = blocks[blocks.Count - 1];
        }
        return sources;
    }

    /// <summary>
    /// Makes the items of a list in a note paragraphs of their own. Two items have to follow each other, since a line of a
    /// sentence can also start with a number or a dash.
    /// </summary>
    private static List<NoteParagraph> SplitAtItems(NoteLine[] lines, PdfUnderstandingWorkBudget budget, PdfInferenceEvidence evidence) {
        var starts = new List<int>();
        PdfLogicalListMarker? previous = null;
        int? pending = null;
        int first = Array.FindIndex(lines, static line => !line.IsMark);
        for (int index = first; index >= 0 && index < lines.Length; index++) {
            budget.Consume();
            // The note itself starts with a mark that is no item.
            if (index == first && lines[index].Lead is not null) continue;
            if (ReadItemMarker(lines[index].Text) is not { } marker) continue;
            if (previous is { } last && marker.Format == last.Format && marker.Prefix == last.Prefix && marker.Suffix == last.Suffix &&
                marker.Ordinal == last.Ordinal + (marker.Ordinal.HasValue ? 1 : 0)) {
                if (pending is int start) starts.Add(start);
                starts.Add(index);
                pending = null;
            } else {
                pending = index;
            }
            previous = marker;
        }
        var paragraphs = new List<NoteParagraph>();
        int from = 0;
        foreach (int start in starts.Where(static start => start > 0).Append(lines.Length)) {
            paragraphs.Add(new NoteParagraph(lines.Skip(from).Take(start - from).Select(static line => line.Source), evidence));
            from = start;
        }
        return paragraphs;
    }

    private static PdfLogicalListMarker? ReadItemMarker(string text) {
        if (!ContentStructureExtractor.TryParseListItemText(text, out string mark, out _, out _)) return null;
        var marker = PdfLogicalListMarker.Parse(mark);
        return marker.IncludesParentNumbers ? null : marker;
    }

    /// <summary>The size most of the text of the document is set in.</summary>
    private static double DominantTextSize(List<PdfUnderstandingSemanticElement>[] elements, PdfUnderstandingWorkBudget budget) {
        var charactersBySize = new Dictionary<double, long>();
        foreach (List<PdfUnderstandingSemanticElement> page in elements) {
            foreach (PdfUnderstandingSemanticElement element in page) {
                budget.Consume();
                double size = Math.Round(element.Region.Lines[0].FontSize, 1);
                charactersBySize[size] = (charactersBySize.TryGetValue(size, out long count) ? count : 0L) + element.Region.Text.Length;
            }
        }
        return charactersBySize.Count == 0 ? 0D : charactersBySize.OrderByDescending(static pair => pair.Value).First().Key;
    }

    /// <summary>One line of a page with what matters for notes.</summary>
    private sealed class NoteLine {
        internal NoteLine(PdfUnderstandingLine source, PdfUnderstandingSemanticElement element, bool isTable) {
            Source = source;
            Element = element;
            IsTable = isTable;
            Text = source.Text.Trim();
        }

        internal PdfUnderstandingLine Source { get; }
        internal PdfUnderstandingSemanticElement Element { get; }
        internal bool IsTable { get; }
        internal string Text { get; }
        internal double Left => Source.XStart;
        internal double Right => Source.XEnd;
        internal double Y => Source.BaselineY;
        internal double Size => Source.FontSize;

        /// <summary>A line of its own that holds nothing but the mark of this line, printed before it.</summary>
        internal NoteLine? MarkLine;
        /// <summary>The line was read as running text of the page; only a mark at the foot can still belong to a note.</summary>
        internal bool IsRunning;
        /// <summary>This line is nothing but a mark that belongs to another line.</summary>
        internal bool IsMark;
        internal NoteMark? Lead;

        internal IEnumerable<PdfTextSpan> Runs() => Source.Words.SelectMany(static word => word.SourceRuns);
    }

    /// <summary>The mark a note starts with, as "1", "a" or "*", and how it is set.</summary>
    private sealed class NoteMark {
        internal NoteMark(string value, bool raised, string suffix) {
            Value = value;
            IsRaised = raised;
            Suffix = suffix;
            Number = int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int number) ? number : null;
        }

        internal string Value { get; }
        internal bool IsRaised { get; }
        internal string Suffix { get; }
        internal int? Number { get; }
        internal bool IsSymbol => !char.IsLetterOrDigit(Value[0]);

        internal bool IsSetLike(NoteMark other) => IsSymbol || other.IsSymbol || IsRaised == other.IsRaised && Suffix == other.Suffix;
    }

    /// <summary>A mark in the text of the page.</summary>
    private sealed class NoteReference {
        internal NoteReference(NoteLine line, List<PdfTextSpan> runs) {
            Line = line;
            Runs = runs;
        }

        internal NoteReference(NoteLine line, PdfTextSpan run, int start, int length) {
            Line = line;
            Part = (run, start, length);
        }

        internal NoteLine Line { get; }
        /// <summary>The runs that hold this mark and nothing else, when there are such runs.</summary>
        internal List<PdfTextSpan>? Runs { get; }
        /// <summary>The characters of the mark in a run that holds other text too.</summary>
        internal (PdfTextSpan Run, int Start, int Length)? Part { get; }
        /// <summary>The mark stands in brackets, as in "(1)".</summary>
        internal bool IsBracketed;
    }

    private sealed class PageNote {
        internal PageNote(NoteMark? mark) => Mark = mark;

        internal NoteMark? Mark { get; }
        internal List<NoteLine> Lines { get; } = new();
        internal NoteReference? Reference;
        /// <summary>Other places in the text that print the mark of this note again.</summary>
        internal List<NoteReference> MoreReferences { get; } = new();
        /// <summary>The note of the page before that runs on here.</summary>
        internal PageNote? Continues;
        internal int Number;

        /// <summary>The mark as the note prints it, which can be a raised glyph or not.</summary>
        internal string Label {
            get {
                string text = Lines[0].Text.TrimStart('(', '[', ' ');
                return Mark is null ? string.Empty : text.Substring(0, Math.Min(Mark.Value.Length, text.Length));
            }
        }

        internal string LastText => Lines[Lines.Count - 1].Text;
    }

    /// <summary>The notes at the foot of a page or of one of its columns.</summary>
    private sealed class PageNoteBlock {
        internal List<PageNote> Notes { get; } = new();
        /// <summary>The marks in the text that these notes belong to.</summary>
        internal HashSet<NoteReference> References { get; } = new();
        internal double Size;
        internal int PageNumber;
        internal NoteLine? Separator;

        internal PageNote Last => Notes[Notes.Count - 1];
        internal double Left => Notes.Min(static note => note.Lines.Min(static line => line.Left));
        internal double Right => Notes.Max(static note => note.Lines.Max(static line => line.Right));
    }

    private sealed class NotePage {
        // The running text at the foot of a page keeps to the last part of its height.
        private const double PageFootStart = 0.85D;
        private static readonly char[] MarkCharacters = "0123456789*\u2020\u2021 ".ToCharArray();
        private static readonly char[] MarkSeparators = { ',', ';', ' ', '\u00A0' };
        private readonly PdfUnderstandingWorkBudget _budget;
        private readonly double _documentTextSize;
        private readonly PdfReadPage _page;
        // Top to bottom.
        private NoteLine[] _lines;
        private readonly Dictionary<string, List<NoteReference>> _references = new(StringComparer.Ordinal);
        private readonly HashSet<NoteReference> _claimed = new();

        internal NotePage(PdfReadPage page, List<PdfUnderstandingSemanticElement> elements, IReadOnlyList<PdfUnderstandingTableCandidate> tables, double documentTextSize, PdfUnderstandingWorkBudget budget) {
            _budget = budget;
            _documentTextSize = documentTextSize;
            _page = page;
            HashSet<PdfUnderstandingLine>? tableLines = tables.Count == 0 ? null
                : new HashSet<PdfUnderstandingLine>(tables.SelectMany(static table => table.SourceLines));
            var lines = new List<NoteLine>();
            foreach (PdfUnderstandingSemanticElement element in elements) {
                bool running = element.Kind is PdfUnderstandingSemanticKind.Header or PdfUnderstandingSemanticKind.Footer;
                // The raised number of a note at the foot of the page looks like the number of the page.
                if (running && (element.Region.Lines.Count > 1 || element.Region.Text.Length > 8)) continue;
                foreach (PdfUnderstandingLine line in element.Region.Lines) {
                    budget.Consume();
                    if (line.SourceKind != PdfLogicalContentSourceKind.Native || Math.Abs(line.RotationDegrees) > 1D ||
                        line.FontSize <= 0D || string.IsNullOrWhiteSpace(line.Text) || line.Words[0].IsSelectionBox) continue;
                    lines.Add(new NoteLine(line, element, element.Kind == PdfUnderstandingSemanticKind.Table || tableLines?.Contains(line) == true) { IsRunning = running, IsMark = running });
                }
            }
            _lines = lines.OrderByDescending(static line => line.Y).ToArray();
        }

        internal bool HasText => _lines.Any(static line => !line.IsRunning);

        internal List<PageNoteBlock> FindBlocks(PageNoteBlock? previous, PageNoteBlock? last) {
            var blocks = new List<PageNoteBlock>();
            if (_lines.Length < 2) return blocks;
            PairMarkLines();
            bool hasLead = false;
            foreach (NoteLine line in _lines) {
                _budget.Consume();
                if (line.IsMark) continue;
                line.Lead ??= ReadLead(line);
                hasLead |= line.Lead is not null;
            }
            if (hasLead) {
                CollectReferences();
                var taken = new HashSet<NoteLine>();
                foreach (NoteLine start in _lines) {
                    if (start.IsMark || start.Lead is null || taken.Contains(start)) continue;
                    if (TryReadBlock(start, previous, last) is not { } block) continue;
                    blocks.Add(block);
                    last = block;
                    _claimed.UnionWith(block.References);
                    foreach (NoteLine line in block.Notes.SelectMany(static note => note.Lines)) taken.Add(line);
                }
            }
            if (blocks.Count == 0) {
                if (previous is not null && TryReadContinuation(previous, double.MinValue) is { } continuation) blocks.Add(continuation);
                return blocks;
            }
            // Columns are read from left to right; a note can run on in the next one.
            blocks.Sort((left, right) => left.Left.CompareTo(right.Left));
            for (int index = 0; index < blocks.Count; index++) {
                AddContinuedLines(blocks[index], index == 0 ? previous : blocks[index - 1], isSamePage: index > 0);
            }
            PageNoteBlock end = blocks[blocks.Count - 1];
            if (TryReadContinuation(end, end.Right) is { } rest) end.Last.Lines.AddRange(rest.Last.Lines);
            foreach (PageNoteBlock block in blocks) block.Separator = FindSeparator(block);
            AddRepeatedReferences(blocks);
            return blocks;
        }

        /// <summary>Gives a note the other places that print its mark, when no other note of the page has the same one.</summary>
        private void AddRepeatedReferences(List<PageNoteBlock> blocks) {
            var notes = new Dictionary<string, PageNote?>(StringComparer.Ordinal);
            foreach (PageNote note in blocks.SelectMany(static block => block.Notes)) {
                _budget.Consume();
                if (note.Mark is { } mark && note.Continues is null) notes[mark.Value] = notes.ContainsKey(mark.Value) ? null : note;
            }
            foreach (KeyValuePair<string, PageNote?> entry in notes) {
                if (entry.Value is not { Reference: { } first } note) continue;
                NoteLine start = note.Lines.Find(static line => !line.IsMark)!;
                if (_references[entry.Key].Count < 2) continue;
                _budget.Consume(_lines.Length);
                // Another small line that starts with this mark, as under a box of the page, has marks of its own.
                if (Array.Exists(_lines, line => !note.Lines.Contains(line) && line.Lead is { } lead && lead.Value == entry.Key && lead.IsSetLike(note.Mark!) &&
                    line.Size <= start.Size * (1D + NoteSizeTolerance))) continue;
                foreach (NoteReference reference in _references[entry.Key]) {
                    _budget.Consume();
                    if (!ReferenceEquals(reference, first) && !_claimed.Contains(reference) && CanRefer(reference, start) &&
                        (note.Mark!.IsSymbol || FollowsWord(reference))) note.MoreReferences.Add(reference);
                }
            }
        }

        // The raised digit of "m2" or "103" is an exponent.
        private static bool FollowsWord(NoteReference reference) {
            if (reference.IsBracketed) return true;
            PdfTextSpan mark = reference.Runs?[0] ?? reference.Part!.Value.Run;
            string before = reference.Part is { } part ? mark.Text.Substring(0, part.Start).TrimEnd() : string.Empty;
            if (before.Length == 0) {
                bool rightToLeft = ReadsRightToLeft(reference.Line.Text);
                PdfTextSpan? nearest = null;
                foreach (PdfTextSpan run in reference.Line.Runs()) {
                    if (string.IsNullOrWhiteSpace(run.Text) || run.FontSize < reference.Line.Size * 0.88D) continue;
                    if (rightToLeft ? run.X > mark.X && !(nearest?.X <= run.X) : run.X < mark.X && !(nearest?.X >= run.X)) nearest = run;
                }
                before = nearest?.Text.TrimEnd() ?? string.Empty;
            }
            if (before.Length == 0) return false;
            char last = before[before.Length - 1];
            if (char.IsDigit(last)) return false;
            int letters = 0;
            while (letters < before.Length && char.IsLetter(before[before.Length - 1 - letters])) letters++;
            return letters == 0 || letters > 2 || PdfWriter.IsEastAsianText(last);
        }

        /// <summary>Joins a raised mark that was read as a line of its own with the line it stands on.</summary>
        private void PairMarkLines() {
            double largest = _lines.Max(static line => line.Size);
            for (int index = 0; index < _lines.Length; index++) {
                NoteLine mark = _lines[index];
                if (mark.Text.Length > 12) continue;
                (string Value, string Suffix)? single = mark.Text.Length > 8 ? null : ParseMark(mark.Text, allowLetter: true);
                if (single is null && !IsMarkList(mark.Text)) continue;
                NoteLine? after = null, inside = null;
                double nearest = double.MaxValue;
                for (int step = -1; step <= 1; step += 2) {
                    for (int other = index + step; other >= 0 && other < _lines.Length && Math.Abs(_lines[other].Y - mark.Y) <= largest * 0.8D; other += step) {
                        _budget.Consume();
                        NoteLine line = _lines[other];
                        if (line.IsRunning || line.IsMark || mark.Size > line.Size * 1.02D || mark.Y - line.Y < -line.Size * 0.1D) continue;
                        bool rightToLeft = ReadsRightToLeft(line.Text);
                        double before = rightToLeft ? mark.Left - line.Right : line.Left - mark.Right;
                        double behind = rightToLeft ? line.Left - mark.Right : mark.Left - line.Right;
                        if (before > -line.Size * 0.3D && before < line.Size * 4D && before < nearest) {
                            after = line;
                            nearest = before;
                        } else if (before <= -line.Size * 0.3D && behind < line.Size && IsRaisedMark(mark.Size, mark.Y - line.Y, line.Size)) {
                            inside = line;
                        }
                    }
                }
                if (inside is not null && !mark.IsRunning) {
                    mark.IsMark = true;
                    List<PdfTextSpan> runs = mark.Runs().Where(static run => !string.IsNullOrWhiteSpace(run.Text)).OrderBy(static run => run.X).ToList();
                    if (single is { } value) AddReference(value.Value, new NoteReference(inside, runs));
                    else AddMarks(inside, string.Concat(runs.Select(static run => run.Text)), runs);
                } else if (after is not null && after.MarkLine is null && single is { } parsed) {
                    mark.IsMark = true;
                    after.MarkLine = mark;
                    after.Lead = new NoteMark(parsed.Value, IsRaisedMark(mark.Size, mark.Y - after.Y, after.Size), parsed.Suffix);
                }
            }
            _lines = Array.FindAll(_lines, static line => !line.IsRunning);
        }

        // "3, 4" refers to two notes.
        private static bool IsMarkList(string text) => (text.IndexOf(',') > 0 || text.IndexOf(';') > 0) &&
            text.Split(MarkSeparators, StringSplitOptions.RemoveEmptyEntries) is { Length: > 1 } marks && marks.All(static mark => ParseMark(mark, allowLetter: true) is not null);

        private static bool IsRaisedMark(double size, double rise, double textSize) =>
            size <= textSize * 0.92D && rise > -textSize * 0.1D && rise < textSize * 0.8D ||
            size <= textSize * 1.02D && rise > textSize * 0.2D && rise < textSize * 0.8D;

        private void AddReference(string mark, NoteReference reference) {
            if (!_references.TryGetValue(mark, out List<NoteReference>? known)) _references.Add(mark, known = new List<NoteReference>());
            known.Add(reference);
        }

        private void CollectReferences() {
            foreach (NoteLine line in _lines) {
                if (line.IsMark) continue;
                // The runs can come in reading order, from right to left, or with the raised ones first as in the cells of tagged tables.
                PdfTextSpan[] runs = line.Runs().Where(static run => !string.IsNullOrWhiteSpace(run.Text)).Distinct().OrderBy(static run => run.X).ToArray();
                _budget.Consume(1 + runs.Length);
                if (runs.Length == 0) continue;
                bool rightToLeft = ReadsRightToLeft(line.Text);
                PdfTextSpan main = runs[0];
                foreach (PdfTextSpan run in runs) {
                    if (run.FontSize > main.FontSize * 1.05D || run.FontSize >= main.FontSize * 0.95D && run.Text.Length > main.Text.Length) main = run;
                }
                for (int index = 0; index < runs.Length; index++) {
                    if (!IsRaised(runs[index], main)) {
                        AddMarksInText(line, runs[index], index == (rightToLeft ? runs.Length - 1 : 0));
                        continue;
                    }
                    int last = index;
                    while (last + 1 < runs.Length && IsRaised(runs[last + 1], main) &&
                        Math.Abs(runs[last + 1].X - runs[last].X - runs[last].Advance) < main.FontSize * 0.2D) last++;
                    // The mark a line starts with is its label.
                    if (rightToLeft ? last < runs.Length - 1 : index > 0) {
                        List<PdfTextSpan> group = runs.Skip(index).Take(last - index + 1).ToList();
                        AddMarks(line, string.Concat(group.Select(static run => run.Text)), group);
                    }
                    index = last;
                }
            }

            static bool IsRaised(PdfTextSpan run, PdfTextSpan main) =>
                run.Text.Trim().Length <= 12 && run.FontSize <= main.FontSize * 0.88D && run.Y - main.Y > main.FontSize * 0.1D ||
                run.Y - main.Y > main.FontSize * 0.2D && run.Text.Trim().Length <= 6;
        }

        private void AddMarks(NoteLine line, string text, List<PdfTextSpan> runs) {
            if (ParseMark(text, allowLetter: true) is { } single) {
                AddReference(single.Value, new NoteReference(line, runs) { IsBracketed = single.Suffix.Length > 0 });
                return;
            }
            int run = 0, runStart = 0;
            for (int start = 0; start < text.Length;) {
                int end = text.IndexOfAny(MarkSeparators, start);
                if (end < 0) end = text.Length;
                if (end > start && ParseMark(text.Substring(start, end - start), allowLetter: true) is { } mark) {
                    while (start >= runStart + runs[run].Text.Length) runStart += runs[run++].Text.Length;
                    AddReference(mark.Value, new NoteReference(line, runs[run], start - runStart, Math.Min(end - runStart, runs[run].Text.Length) - (start - runStart)));
                }
                start = end + 1;
            }
        }

        // Superscript digits and asterisks are raised by their glyphs.
        private void AddMarksInText(NoteLine line, PdfTextSpan run, bool starts) {
            string text = run.Text;
            for (int index = 0; index < text.Length; index++) {
                if (!IsRaisedGlyph(text[index])) continue;
                int end = index;
                while (end + 1 < text.Length && IsRaisedGlyph(text[end + 1])) end++;
                bool label = starts && string.IsNullOrWhiteSpace(text.Substring(0, index));
                if (!label && ParseMark(text.Substring(index, end - index + 1), allowLetter: false) is { } mark) {
                    int length = end - index + 1;
                    AddReference(mark.Value, text.Trim().Length == length ? new NoteReference(line, new List<PdfTextSpan> { run }) : new NoteReference(line, run, index, length));
                }
                index = end;
            }
        }

        /// <summary>Reads the notes from this line to the foot of its column, or nothing when it does not start any.</summary>
        private PageNoteBlock? TryReadBlock(NoteLine start, PageNoteBlock? previous, PageNoteBlock? last) {
            NoteMark lead = start.Lead!;
            NoteReference? firstReference = FindReference(lead, start);
            // "4 October" is the start of a row or a sentence, not the note of "(4)".
            if (firstReference?.IsBracketed == true && lead is { IsRaised: false, IsSymbol: false, Suffix.Length: 0 }) return null;
            bool referenced = firstReference is not null;
            // The mark can stand where little else does, as after a repealed article; the numbers of the notes still count on.
            bool counts = last?.Last.Mark is { Number: int number } lastMark && lead.Number == number + 1 && lead.IsSetLike(lastMark) &&
                (Math.Abs(start.Size - last.Size) <= last.Size * NoteSizeTolerance ||
                    lead.IsRaised && start.Size > last.Size && _references.ContainsKey(lead.Value));
            if (!referenced && !counts || start.IsTable && !referenced) return null;
            double largest = firstReference is null ? start.Size * (1D + NoteSizeTolerance) : firstReference.Line.Size * MaximumNoteSizeRatio;
            if (ReadColumn(start, largest, out NoteLine? above) is not { } column || !HoldsText(column, start)) return null;
            if (above is not null && above.Element.Kind == PdfUnderstandingSemanticKind.Heading && !ReferenceEquals(above.Element, start.Element) &&
                above.Y - start.Y < start.Size * 3.5D && above.Text.Length < 60 &&
                !ContentStructureExtractor.EndsWithSentenceTerminal(above.Text.TrimEnd(MarkCharacters))) return null;

            var block = new PageNoteBlock { Size = start.Size };
            PageNote? note = null;
            int starts = 0, known = 0;
            int? current = null;
            double left = Edge(start);
            foreach (NoteLine line in column) {
                NoteReference? reference = null;
                bool isStart = ReferenceEquals(line, start);
                if (!isStart && line.Lead is { } mark && (mark.IsSetLike(lead) || FindReference(mark, start) is not null)) {
                    reference = FindReference(mark, start, block);
                    // Notes start with raised marks here, so the item this began with is part of a list above them.
                    if (mark.IsRaised && !lead.IsRaised && !mark.IsSymbol && !lead.IsSymbol) return null;
                    // An item of a list inside a note.
                    if (!mark.IsSetLike(lead) && mark.Suffix.Length == 0) {
                        note!.Lines.Add(line);
                        continue;
                    }
                    bool next = current.HasValue && mark.Number > current && mark.Number <= current + (reference is null ? 1 : 5);
                    isStart = mark.Number.HasValue
                        ? (next || !current.HasValue && reference is not null) && (mark.IsRaised || Math.Abs(Edge(line) - left) < line.Size * 1.5D)
                        : mark.IsRaised && mark.IsSymbol || reference is not null && (mark.IsRaised || mark.IsSymbol);
                } else if (isStart) {
                    reference = FindReference(lead, start);
                }
                if (isStart) {
                    // A mark that comes again, as an asterisk does in every column, belongs to one note.
                    note = new PageNote(line.Lead) { Reference = reference is null || _claimed.Contains(reference) || block.References.Contains(reference) ? null : reference };
                    if (reference is not null) block.References.Add(reference);
                    block.Notes.Add(note);
                    starts++;
                    if (reference is not null) known++;
                    if (line.Lead!.Number.HasValue) current = line.Lead.Number;
                }
                if (line.MarkLine is not null) note!.Lines.Add(line.MarkLine);
                note!.Lines.Add(line);
            }
            // A list of all notes or sources of the document has few marks on its own page.
            if (counts && firstReference is null) known++;
            if (known * 2 < starts) return null;
            // The mark of the first note can stand in a short heading.
            if (above is not null && StandsUnderTable(above, start) && !block.References.Any(reference => IsBodyText(reference.Line))) return null;
            return block;

            static double Edge(NoteLine line) => ReadsRightToLeft(line.Text) ? (line.MarkLine ?? line).Right : (line.MarkLine ?? line).Left;
        }

        private NoteReference? FindReference(NoteMark mark, NoteLine start, PageNoteBlock? block = null) {
            if (!_references.TryGetValue(mark.Value, out List<NoteReference>? references)) return null;
            NoteReference? best = null;
            int bestRank = -1;
            foreach (NoteReference reference in references) {
                _budget.Consume();
                NoteLine line = reference.Line;
                if (!CanRefer(reference, start)) continue;
                // The same mark can refer to another note in every column.
                int rank = (_claimed.Contains(reference) || block?.References.Contains(reference) == true ? 0 : 8) + (line.Left < start.Right && line.Right > start.Left ? 4 : 0) +
                    (mark.IsSymbol || FollowsWord(reference) ? 2 : 0) + (reference.Runs is null ? 0 : 1);
                // Of two that fit as well, the lower one is nearer to the note.
                if (rank < bestRank) continue;
                best = reference;
                bestRank = rank;
            }
            return best;
        }

        private static bool CanRefer(NoteReference reference, NoteLine start) {
            NoteLine line = reference.Line;
            return !(line.IsTable && !IsRunningText(line)) && line.Y > start.Y && start.Size <= line.Size * MaximumNoteSizeRatio && ReadsAsText(line);
        }

        // Cells of a table that was not recognized, and values of a chart, are no text a note belongs to.
        private static bool ReadsAsText(NoteLine line) {
            // The last line of a paragraph can hold little more than the mark.
            if (!line.IsTable && line.Element.Region.Lines.Count > 1 && line.Element.Region.Text is var whole &&
                CountLetters(whole) is var all && all >= 40 && all > whole.Count(char.IsDigit) * 4) return true;
            int letters = CountLetters(line.Text);
            return letters >= 3 && letters > line.Text.Count(char.IsDigit) &&
                (line.Element.Kind == PdfUnderstandingSemanticKind.Heading || CountLetters(line.Element.Region.Text) >= 20);
        }

        // Chinese and Japanese characters say about as much as two letters.
        private static int CountLetters(string text) {
            int count = 0;
            foreach (char character in text) {
                if (char.IsLetter(character)) count += PdfWriter.IsEastAsianText(character) ? 2 : 1;
            }
            return count;
        }

        private static bool IsRunningText(NoteLine line) {
            string text = line.IsTable ? line.Text : line.Element.Region.Text;
            int length = text.Length + text.Count(static character => PdfWriter.IsEastAsianText(character));
            return length >= 45 && text.Count(char.IsDigit) * 5 < length;
        }

        // The title and the cells of a table refer to the notes of the table.
        private bool IsBodyText(NoteLine line) {
            if (!IsRunningText(line) || line.Size < _documentTextSize * 0.9D) return false;
            if (line.Element.Kind == PdfUnderstandingSemanticKind.Caption) return false;
            if (!line.IsTable && line.Element.Kind != PdfUnderstandingSemanticKind.Heading) return true;
            string text = line.IsTable ? line.Text : line.Element.Region.Text;
            for (int index = 1; index < text.Length; index++) {
                // "Table I." names a table; a comma separates words in a title as well.
                if (!char.IsLetter(text[index - 1]) || char.IsUpper(text[index - 1])) continue;
                if (text[index] is '.' or '?' or '!' or '\u3002' or '\u061F' || line.IsTable && text[index] is ',' or ';' or '\u3001' or '\uFF0C' or '\u060C') return true;
            }
            return false;
        }

        // Values and other short pieces are cells of a table or labels of a chart.
        private bool HoldsText(List<NoteLine> lines, NoteLine start) {
            int letters = 0, digits = 0, pieces = 0;
            bool startsNote = false;
            foreach (NoteLine line in lines) {
                // "Id." or the number of a section is a whole note.
                if (line.Lead is { IsRaised: true } mark && line.Text.Any(char.IsLetter) && FindReference(mark, start) is not null) {
                    letters += Math.Max(3, line.Text.Count(char.IsLetter));
                    startsNote = true;
                    continue;
                }
                int own = line.Text.Count(char.IsLetter);
                letters += own;
                digits += line.Text.Count(char.IsDigit);
                // A short line can end the first one of a note, and a long one with numbers between commas lists them in a sentence.
                if (own < 3 && !startsNote && !(line.Text.Length >= 20 && line.Text.Count(static character => character == ',') >= 3)) pieces++;
                startsNote = false;
            }
            return letters >= 3 && letters * 4 > digits && (pieces < 3 || pieces * 3 <= lines.Count);
        }

        private bool StandsUnderTable(NoteLine above, NoteLine start) {
            // The notes of a table can stand at the foot of the page, well below it.
            double y = above.Y;
            for (int index = Array.IndexOf(_lines, above); index >= 0; index--) {
                _budget.Consume();
                NoteLine line = _lines[index];
                if (line.IsMark) continue;
                if (line.Y - y > start.Size * 8D) return false;
                if (line.IsTable || !ReadsAsText(line) && line.Text.Any(char.IsDigit)) return true;
                if (line.Size > start.Size * (1D + NoteSizeTolerance)) return false;
                y = line.Y;
            }
            return false;
        }

        /// <summary>
        /// The lines from the start to the foot of its column, when all of them are set like the start. The line above is
        /// the nearest one in the same column.
        /// </summary>
        private List<NoteLine>? ReadColumn(NoteLine start, double largest, out NoteLine? above) {
            above = null;
            double left = start.Left, right = start.Right;
            var column = new List<NoteLine>();
            int position = Array.IndexOf(_lines, start);
            for (int index = position - 1; index >= 0; index--) {
                _budget.Consume();
                NoteLine line = _lines[index];
                if (line.IsMark || !Overlaps(line) || line.Y - start.Y < start.Size * 0.5D) continue;
                above = line;
                break;
            }
            // A line on the same height that was sorted before the start.
            int first = position;
            while (first > 0 && _lines[first - 1].Y - start.Y < start.Size * 0.3D) first--;
            double lastY = start.Y, pitch = 0D;
            int? number = null;
            for (int index = first; index < _lines.Length; index++) {
                _budget.Consume();
                NoteLine line = _lines[index];
                if (line.IsMark || !ReferenceEquals(line, start) && !Overlaps(line) && !EndsRow(line)) continue;
                double gap = lastY - line.Y;
                // One of several notes can be set larger; its number still counts on.
                if (line.Size > largest && line.Lead is { IsRaised: true, Number: { } next } && next == number + 1) largest = line.Size;
                if (line.Lead?.Number is { } current && (current == number + 1 || ReferenceEquals(line, start))) number = current;
                bool small = line.Size <= largest;
                if (!small || gap > Math.Max(pitch, start.Size * 1.2D) * 2.2D && line.Lead is null) {
                    // What follows after a gap at the very foot is the number of the page or its running text.
                    if (gap > start.Size * 1.8D && IsPageFoot(index, gap > start.Size * 3D ? 320 : 160)) break;
                    return null;
                }
                if (gap > start.Size * 0.5D) pitch = Math.Max(pitch, Math.Min(gap, start.Size * 2D));
                column.Add(line);
                left = Math.Min(left, line.Left);
                right = Math.Max(right, line.Right);
                lastY = line.Y;
            }
            return InReadingOrder(column);

            // A piece of the same line after a wider space; further away, or in another size, stands the next column.
            bool EndsRow(NoteLine line) => line.Lead is null && Math.Abs(line.Size - start.Size) <= start.Size * NoteSizeTolerance && Math.Abs(line.Y - lastY) < start.Size * 0.3D &&
                line.Left > right && line.Left - right < start.Size * 1.5D;
            bool Overlaps(NoteLine line) => Math.Min(line.Right, right) - Math.Max(line.Left, left) > Math.Min(1D, (line.Right - line.Left) * 0.5D);
        }

        private bool IsPageFoot(int index, int maximumCharacters) {
            NoteLine first = _lines[index];
            double y = first.Y;
            if (_page.TransformBoundsToVisual(first.Left, y, first.Right, y + first.Size).Bottom < _page.GetInteractionPageSize().Height * PageFootStart) return false;
            int characters = 0;
            for (; index < _lines.Length; index++) {
                NoteLine line = _lines[index];
                if (y - line.Y > line.Size * 2.5D) return false;
                characters += line.Text.Length;
            }
            return characters <= maximumCharacters;
        }

        private static List<NoteLine> InReadingOrder(List<NoteLine> lines) {
            var ordered = new List<NoteLine>(lines.Count);
            for (int index = 0; index < lines.Count;) {
                int end = index + 1;
                while (end < lines.Count && lines[index].Y - lines[end].Y < lines[index].Size * 0.4D) end++;
                IEnumerable<NoteLine> row = lines.Skip(index).Take(end - index);
                ordered.AddRange(end - index > 1 && row.Count(static line => ReadsRightToLeft(line.Text)) * 2 > end - index
                    ? row.OrderByDescending(static line => line.Right) : row.OrderBy(static line => line.Left));
                index = end;
            }
            return ordered;
        }

        /// <summary>Takes the small lines right above the first note as the end of the note the page before left open.</summary>
        private void AddContinuedLines(PageNoteBlock block, PageNoteBlock? previous, bool isSamePage) {
            if (previous is null || Math.Abs(previous.Size - block.Size) > block.Size * NoteSizeTolerance) return;
            NoteLine start = block.Notes[0].Lines.First(static line => !line.IsMark);
            List<NoteLine> lines = ReadUp(Array.IndexOf(_lines, start) - 1, start, out bool closed);
            if (lines.Count == 0 || !closed) return;
            if (isSamePage) {
                previous.Last.Lines.AddRange(InReadingOrder(lines));
                return;
            }
            var note = new PageNote(null) { Continues = previous.Last };
            note.Lines.AddRange(InReadingOrder(lines));
            block.Notes.Insert(0, note);
        }

        /// <summary>Reads a foot of the page, or of the column that starts after the given position, that holds nothing but the rest of a note.</summary>
        private PageNoteBlock? TryReadContinuation(PageNoteBlock previous, double after) {
            if (ContentStructureExtractor.EndsWithSentenceTerminal(previous.Last.LastText)) return null;
            int foot = _lines.Length - 1;
            while (foot >= 0 && (_lines[foot].IsMark || _lines[foot].Left <= after || PdfTextSimilarity.IsPageNumberText(_lines[foot].Text))) foot--;
            if (foot < 1 || Math.Abs(_lines[foot].Size - previous.Size) > previous.Size * NoteSizeTolerance || _lines[foot].IsTable) return null;
            List<NoteLine> lines = ReadUp(foot - 1, _lines[foot], out bool closed);
            lines.Add(_lines[foot]);
            // A number alone is the last cell of a table that stands above its notes.
            if (!closed || !lines[0].Text.Any(char.IsLetter) || lines.Exists(static line => line.Lead is { IsRaised: true, IsSymbol: false } && line.Lead.Number.HasValue)) return null;
            var block = new PageNoteBlock { Size = previous.Size };
            var note = new PageNote(previous.Last.Mark) { Continues = previous.Last };
            note.Lines.AddRange(InReadingOrder(lines));
            block.Notes.Add(note);
            block.Separator = FindSeparator(block);
            return block;
        }

        /// <summary>
        /// The lines above that are set like the given one, top to bottom. They are closed when larger text or a separator
        /// stands above them at a distance.
        /// </summary>
        private List<NoteLine> ReadUp(int index, NoteLine below, out bool closed) {
            closed = false;
            var lines = new List<NoteLine>();
            double left = below.Left, right = below.Right, y = below.Y, pitch = 0D, size = below.Size;
            for (; index >= 0; index--) {
                _budget.Consume();
                NoteLine line = _lines[index];
                if (line.IsMark || Math.Min(line.Right, right) - Math.Max(line.Left, left) <= 1D) continue;
                double gap = line.Y - y;
                if (Math.Abs(line.Size - size) > size * NoteSizeTolerance || IsSeparator(line)) {
                    closed = line.Size > size || IsSeparator(line);
                    break;
                }
                if (gap > Math.Max(size * 1.7D, pitch * 1.3D) || line.IsTable ||
                    line.Element.Kind is PdfUnderstandingSemanticKind.Caption or PdfUnderstandingSemanticKind.Table) break;
                pitch = Math.Max(pitch, gap);
                y = line.Y;
                left = Math.Min(left, line.Left);
                right = Math.Max(right, line.Right);
                lines.Insert(0, line);
            }
            return lines;
        }

        private NoteLine? FindSeparator(PageNoteBlock block) {
            NoteLine first = block.Notes[0].Lines[0];
            double left = block.Left, right = block.Right;
            for (int index = Array.IndexOf(_lines, first) - 1; index >= 0 && _lines[index].Y - first.Y < first.Size * 4D; index--) {
                _budget.Consume();
                if (IsSeparator(_lines[index]) && _lines[index].Left < right && _lines[index].Right > left) return _lines[index];
            }
            return null;
        }

        private static bool IsSeparator(NoteLine line) =>
            line.Text.Length >= 5 && line.Text.All(static character => character is '_' or '-' or '\u2013' or '\u2014' or '\u2015' or '\u2500' or ' ');

        /// <summary>Takes the lines of the notes out of the text and puts one element for each note in their place.</summary>
        internal List<PdfUnderstandingSemanticElement> WithNotes(List<PdfUnderstandingSemanticElement> elements, List<List<NoteParagraph>> groups,
            IEnumerable<PdfUnderstandingLine> separators) {
            var owners = new Dictionary<PdfUnderstandingLine, List<NoteParagraph>?>();
            foreach (PdfUnderstandingLine separator in separators) owners[separator] = null;
            foreach (List<NoteParagraph> group in groups) {
                foreach (NoteParagraph paragraph in group) {
                    foreach (PdfUnderstandingLine line in paragraph.Lines) owners[line] = group;
                }
            }
            double? bodySize = BodySize(owners);
            var result = new List<PdfUnderstandingSemanticElement>(elements.Count + owners.Count);
            var written = new HashSet<List<NoteParagraph>>();
            foreach (PdfUnderstandingSemanticElement element in elements) {
                IReadOnlyList<PdfUnderstandingLine> lines = element.Region.Lines;
                _budget.Consume(1 + lines.Count);
                if (!lines.Any(owners.ContainsKey)) {
                    result.Add(WithoutNoteSizedHeading(element, bodySize));
                    continue;
                }
                var text = new List<PdfUnderstandingLine>();
                foreach (PdfUnderstandingLine line in lines) {
                    if (!owners.TryGetValue(line, out List<NoteParagraph>? group)) {
                        text.Add(line);
                        continue;
                    }
                    FlushText();
                    if (group is null) {
                        result.Add(new PdfUnderstandingSemanticElement(CreateLineRegion(element.Region, line), PdfUnderstandingSemanticKind.Footer, 0.9D,
                            new[] { new PdfInferenceEvidence("semantic-note-separator", "The line separates the notes from the text of the page.", 0.4D) }));
                    } else if (written.Add(group)) {
                        // Short notes of columns side by side are read row by row; keep the notes of a column together.
                        foreach (NoteParagraph paragraph in group) {
                            result.Add(new PdfUnderstandingSemanticElement(new PdfUnderstandingRegion(paragraph.Lines, null, element.Region.Evidence),
                                PdfUnderstandingSemanticKind.Footnote, 0.9D, new[] { paragraph.Evidence }));
                        }
                    }
                }
                FlushText();

                void FlushText() {
                    if (text.Count == 0) return;
                    var rest = new PdfUnderstandingSemanticElement(new PdfUnderstandingRegion(text.ToArray(), null, element.Region.Evidence),
                        element.Kind, element.Confidence, element.Evidence, element.Level) { TaggedParagraph = element.TaggedParagraph };
                    result.Add(WithoutNoteSizedHeading(rest, bodySize));
                    text.Clear();
                }
            }
            return result;
        }

        /// <summary>Leaves out the tables that were made of notes, as the short ones of columns side by side.</summary>
        internal IReadOnlyList<PdfUnderstandingTableCandidate> WithoutNoteTables(
            IReadOnlyList<PdfUnderstandingTableCandidate> tables, List<List<NoteParagraph>> groups) {
            if (tables.Count == 0) return tables;
            var notes = new HashSet<PdfUnderstandingLine>(groups.SelectMany(static group => group).SelectMany(static paragraph => paragraph.Lines));
            var tableElements = new HashSet<PdfUnderstandingLine>(_lines.Where(static line => line.Element.Kind == PdfUnderstandingSemanticKind.Table)
                .Select(static line => line.Source));
            PdfUnderstandingTableCandidate[] kept = tables.Where(table => {
                int count = table.SourceLines.Count(notes.Contains);
                return count == 0 || count < table.SourceLines.Count &&
                    (count * 2 < table.SourceLines.Count || table.SourceLines.Any(line => !notes.Contains(line) && tableElements.Contains(line)));
            }).ToArray();
            return kept.Length == tables.Count ? tables : kept;
        }

        private double? BodySize(Dictionary<PdfUnderstandingLine, List<NoteParagraph>?> notes) {
            var charactersBySize = new Dictionary<double, int>();
            foreach (NoteLine line in _lines) {
                if (line.IsMark || line.IsTable || notes.ContainsKey(line.Source)) continue;
                double size = Math.Round(line.Size, 1);
                charactersBySize[size] = (charactersBySize.TryGetValue(size, out int count) ? count : 0) + line.Text.Length;
            }
            return charactersBySize.Count == 0 ? null : charactersBySize.OrderByDescending(static pair => pair.Value).First().Key;
        }

        /// <summary>Reads the mark at the start of a line that has text after it.</summary>
        private static NoteMark? ReadLead(NoteLine line) {
            IReadOnlyList<PdfUnderstandingWord> words = line.Source.Words;
            string text = string.Empty;
            // "( 1 )" can be read as three words.
            for (int count = 1; count < words.Count && count <= 3; count++) {
                text += words[count - 1].Text;
                if (text.Length > 8) break;
                if (text is "(" or "[" or "(1" || text[0] is '(' or '[' && count < 3 && text[text.Length - 1] is not (')' or ']')) continue;
                if (ParseMark(text, allowLetter: true) is not { } mark) break;
                PdfUnderstandingWord word = words[count - 1], next = words[count];
                bool raised = word.FontSize <= next.FontSize * 0.88D || word.BaselineY - next.BaselineY > next.FontSize * 0.1D || text.Any(IsRaisedGlyph);
                // A letter on the line of its text starts an item of a list, or a sentence.
                if (char.IsLetter(mark.Value[0]) && !raised) return null;
                return new NoteMark(mark.Value, raised, mark.Suffix);
            }

            string first = words[0].Text;
            int glyphs = 0;
            while (glyphs < first.Length && IsRaisedGlyph(first[glyphs])) glyphs++;
            if (glyphs > 0 && glyphs < first.Length && ParseMark(first.Substring(0, glyphs), allowLetter: false) is { } glyph) return new NoteMark(glyph.Value, raised: true, string.Empty);

            // A small mark right against the first word.
            PdfTextSpan? lead = null, rest = null;
            foreach (PdfTextSpan run in words[0].SourceRuns) {
                if (string.IsNullOrWhiteSpace(run.Text)) continue;
                if (lead is null) lead = run;
                else { rest = run; break; }
            }
            if (lead is null || rest is null || lead.FontSize > rest.FontSize * 0.88D && lead.Y - rest.Y <= rest.FontSize * 0.1D) return null;
            return ParseMark(lead.Text.Trim(), allowLetter: true) is { } small ? new NoteMark(small.Value, raised: true, small.Suffix) : null;
        }

        private static bool IsRaisedGlyph(char character) => SuperscriptDigit(character) >= 0 || NormalizeSymbol(character) is '*' or '\u2020' or '\u2021';

        private static int SuperscriptDigit(char character) => character switch {
            '\u2070' => 0,
            '\u00B9' => 1,
            '\u00B2' => 2,
            '\u00B3' => 3,
            >= '\u2074' and <= '\u2079' => character - '\u2070',
            _ => -1
        };

        private static char NormalizeSymbol(char character) => character switch {
            '*' or '\u2217' or '\u204E' or '\uFF0A' or '\u2731' => '*',
            '\u2020' or '\u2021' or '\u00A7' or '\u00B6' or '#' or '\u2016' => character,
            _ => '\0'
        };

        /// <summary>Reads text that is nothing but a mark: a number, a letter or symbols, with or without brackets or a stop.</summary>
        private static (string Value, string Suffix)? ParseMark(string text, bool allowLetter) {
            text = text.Trim();
            int start = 0, end = text.Length;
            bool opened = end > 0 && text[0] is '(' or '[';
            if (opened) start++;
            while (end > start && text[end - 1] is ')' or ']' or '.' or ':') end--;
            string suffix = (opened ? "(" : string.Empty) + text.Substring(end).Replace(" ", string.Empty);
            string core = text.Substring(start, end - start).Trim();
            if (core.Length == 0 || core.Length > 4 || suffix.Length > 2) return null;
            var value = new StringBuilder(core.Length);
            int digits = 0, letters = 0, symbols = 0;
            foreach (char character in core) {
                int digit = SuperscriptDigit(character);
                if (digit < 0 && char.IsDigit(character)) digit = (int)char.GetNumericValue(character);
                if (digit >= 0) {
                    if (letters + symbols > 0) return null;
                    digits++;
                    value.Append((char)('0' + digit));
                } else if (NormalizeSymbol(character) is var symbol && symbol != '\0') {
                    if (letters + digits > 0) return null;
                    symbols++;
                    value.Append(symbol);
                } else if (allowLetter && char.IsLetter(character) && letters == 0 && symbols == 0) {
                    letters++;
                    value.Append(character);
                } else {
                    return null;
                }
            }
            if (digits > 0 && value[0] == '0') return null;
            return (value.ToString(), suffix);
        }

        private static bool ReadsRightToLeft(string text) {
            int letters = 0, rightToLeft = 0;
            foreach (char character in text) {
                if (!char.IsLetter(character)) continue;
                letters++;
                if (OfficeTextElements.IsRightToLeftScalar(character)) rightToLeft++;
            }
            return rightToLeft * 2 > letters;
        }
    }
}
