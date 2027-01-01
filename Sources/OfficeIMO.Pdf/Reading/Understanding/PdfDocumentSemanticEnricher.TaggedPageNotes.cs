namespace OfficeIMO.Pdf;

internal static partial class PdfDocumentSemanticEnricher {
    /// <summary>The lines of one paragraph of a note and why they are read as one.</summary>
    private sealed class NoteParagraph {
        internal NoteParagraph(IEnumerable<PdfUnderstandingLine> lines, PdfInferenceEvidence evidence) {
            Lines = lines.ToArray();
            Evidence = evidence;
        }

        internal PdfUnderstandingLine[] Lines { get; }
        internal PdfInferenceEvidence Evidence { get; }
    }

    /// <summary>The notes the tags link on a page, by the lines they own.</summary>
    private sealed class TaggedPageNotes {
        internal static readonly TaggedPageNotes None = new();

        private readonly Dictionary<PdfUnderstandingLine, PdfTaggedNoteSource> _noteByLine = new();
        private readonly Dictionary<PdfTaggedNoteSource, List<PdfUnderstandingLine>> _lines = new();
        private readonly HashSet<PdfTaggedNoteSource> _keptAsRead = new();
        private readonly HashSet<PdfTextSpan> _references = new();

        private TaggedPageNotes() { }

        internal TaggedPageNotes(PdfTaggedNoteSource[] sources, List<PdfUnderstandingSemanticElement> elements, int pageNumber,
            PdfReadPage readPage, TaggedContentRoleIndex? roles, PdfUnderstandingWorkBudget budget) {
            Sources = sources;
            var owners = new Dictionary<PdfTextSpan, PdfTaggedNoteSource>();
            foreach (PdfTaggedNoteSource source in sources) {
                budget.Consume(1L + source.BodyRuns.Count);
                _references.UnionWith(source.References.SelectMany(static reference => reference.Pieces).Select(static piece => piece.Run));
                foreach (PdfTextSpan run in source.BodyRuns) owners[run] = source;
            }
            var keys = new List<MarkedContentKey>();
            var keySet = new HashSet<MarkedContentKey>();
            foreach (PdfUnderstandingSemanticElement element in elements) {
                foreach (PdfUnderstandingLine line in element.Region.Lines) {
                    budget.Consume(1L + line.Words.Count);
                    PdfTaggedNoteSource? owner = null;
                    bool hasOtherText = false;
                    foreach (PdfTextSpan run in line.Words.SelectMany(static word => word.SourceRuns)) {
                        if (string.IsNullOrWhiteSpace(run.Text)) continue;
                        if (!owners.TryGetValue(run, out PdfTaggedNoteSource? own)) {
                            hasOtherText = true;
                        } else if (owner is null || ReferenceEquals(owner, own)) {
                            owner = own;
                        } else {
                            hasOtherText = true;
                            _keptAsRead.Add(own);
                        }
                    }
                    if (owner is null) continue;
                    if (hasOtherText) {
                        _keptAsRead.Add(owner);
                        continue;
                    }
                    if (!_lines.TryGetValue(owner, out List<PdfUnderstandingLine>? lines)) _lines.Add(owner, lines = new List<PdfUnderstandingLine>());
                    // The items of a list in a note stay items; a note that itself starts like one is no list.
                    if (element.Kind == PdfUnderstandingSemanticKind.ListItem && ReferenceEquals(line, element.Region.Lines[0]) &&
                        lines.Exists(static earlier => earlier.Text.Trim().Length > 4)) _keptAsRead.Add(owner);
                    if (roles is not null) {
                        CollectDistinctMarkedContent(line, keys, keySet);
                        if (keys.Exists(key => roles.GetListContent(pageNumber, readPage, key).HasValue)) _keptAsRead.Add(owner);
                        ParagraphOwners[line] = roles.GetParagraphOwner(pageNumber, readPage, keys);
                    }
                    _noteByLine.Add(line, owner);
                    lines.Add(line);
                }
            }
        }

        internal PdfTaggedNoteSource[] Sources { get; } = Array.Empty<PdfTaggedNoteSource>();
        private Dictionary<PdfUnderstandingLine, int?> ParagraphOwners { get; } = new();

        internal PdfTaggedNoteSource? FindNote(PdfUnderstandingLine line) => _noteByLine.TryGetValue(line, out PdfTaggedNoteSource? note) ? note : null;
        internal bool IsReference(PdfNoteReference reference) => reference.Pieces.Any(piece => _references.Contains(piece.Run));

        /// <summary>Leaves a note with a table as it was read. A table made of the lines of several notes is none.</summary>
        internal void KeepNotesWithTables(IReadOnlyList<PdfUnderstandingTableCandidate> tables) {
            foreach (PdfUnderstandingTableCandidate table in tables) {
                PdfTaggedNoteSource?[] owners = table.SourceLines.Select(FindNote).Distinct().ToArray();
                if (table.TaggedSegment is null && owners.Length > 1 && owners.All(static owner => owner is not null)) continue;
                foreach (PdfTaggedNoteSource? owner in owners) {
                    if (owner is not null) _keptAsRead.Add(owner);
                }
            }
        }

        /// <summary>Returns the paragraphs of a note, or none when the note stays as it was read.</summary>
        internal List<NoteParagraph> ReadParagraphs(PdfTaggedNoteSource note, IEnumerable<PdfUnderstandingLine> markLines) {
            var paragraphs = new List<NoteParagraph>();
            if (_keptAsRead.Contains(note) || !_lines.TryGetValue(note, out List<PdfUnderstandingLine>? lines)) return paragraphs;
            double left = lines.Min(static line => line.XStart), right = lines.Max(static line => line.XEnd);
            var current = new List<PdfUnderstandingLine>(markLines);
            for (int index = 0; index < lines.Count; index++) {
                if (index > 0 && StartsParagraph(lines[index - 1], lines[index])) Flush();
                current.Add(lines[index]);
            }
            Flush();
            return paragraphs;

            bool StartsParagraph(PdfUnderstandingLine previous, PdfUnderstandingLine next) =>
                previous.Text.Trim().Length > 4 &&
                ParagraphOwners.TryGetValue(previous, out int? before) && ParagraphOwners.TryGetValue(next, out int? after) &&
                before.HasValue && after.HasValue && before != after && !RunsOn(previous, next, left, right);

            void Flush() {
                paragraphs.Add(new NoteParagraph(current, new PdfInferenceEvidence("semantic-tagged-note", "The tags of the document name this text a note.", 0.6D)));
                current = new List<PdfUnderstandingLine>();
            }
        }
    }
}
