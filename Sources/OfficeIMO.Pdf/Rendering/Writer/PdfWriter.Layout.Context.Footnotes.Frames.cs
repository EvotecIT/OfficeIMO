namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>The notes of a page that holds text columns. Null on other pages, which add their notes one below the other.</summary>
        private FramedFootnotes? framedFootnotes;

        private readonly record struct FootnoteFrame(double Left, double Width);

        /// <summary>Notes that share one area at the end of the page and fill its frames evenly, one after the other.</summary>
        private sealed class FramedFootnotes {
            public FramedFootnotes(FootnoteFrame[] frames) { Frames = frames; }
            public FootnoteFrame[] Frames { get; }
            /// <summary>Whether the notes ask for these frames themselves, whatever the text does.</summary>
            public bool AreAuthored { get; init; }
            /// <summary>The page's notes in their order, each from where it starts on this page.</summary>
            public IReadOnlyList<FootnoteCursor> Notes { get; set; } = Array.Empty<FootnoteCursor>();
        }

        /// <summary>The first note of a page can ask for columns of its own, which then hold all notes of the page.</summary>
        private void SelectNoteColumns(PdfFootnoteDefinition first) {
            if (framedFootnotes is { Notes.Count: > 0 } || pageFootnotes.Count > 0) return;
            int count = first.NoteColumnCount;
            if (count > 0) {
                PdfCreateOptions page = activeColumnFlow?.ParentOptions ?? footnotePageOptions ?? currentOpts;
                double left = page.MarginLeft.ToPoints(), usable = page.PageWidth.ToPoints() - left - page.MarginRight.ToPoints();
                var (frame, gap) = PdfFootnoteOptions.GetNoteColumns(usable, count);
                framedFootnotes = new FramedFootnotes(Enumerable.Range(0, count).Select(column => new FootnoteFrame(left + column * (frame + gap), frame)).ToArray()) { AreAuthored = true };
            // Text columns without notes leave their frames behind, which notes below their own text column do not use.
            } else if (framedFootnotes?.AreAuthored == true || first.StaysInTextColumn) framedFootnotes = null;
        }

        private sealed class FramedFootnotePlan {
            public FramedFootnotePlan(IReadOnlyList<FootnoteCursor> notes, List<FootnoteFragment> fragments, int started, int complete, double height) {
                Notes = notes; Fragments = fragments; Started = started; Complete = complete; Height = height;
            }
            public IReadOnlyList<FootnoteCursor> Notes { get; }
            public List<FootnoteFragment> Fragments { get; }
            /// <summary>How many of the notes have a part on the page, and how many end on it.</summary>
            public int Started { get; }
            public int Complete { get; }
            public bool Continues => Complete < Notes.Count;
            /// <summary>The height of the highest frame, and from the separator on that of the whole area.</summary>
            public double Height { get; }
            public double AreaHeight { get; set; }
        }

        /// <summary>Fills one frame after the other. What is left over when the frames are full stays out of the plan.</summary>
        private FramedFootnotePlan FillFootnoteFrames(IReadOnlyList<FootnoteCursor> notes, FootnoteFrame[] frames, double height) {
            var fragments = new List<FootnoteFragment>();
            int frame = 0, started = 0, complete = 0;
            double used = 0D, highest = 0D;
            foreach (FootnoteCursor note in notes) {
                FootnoteCursor cursor = note;
                while (frame < frames.Length) {
                    cancellationToken.ThrowIfCancellationRequested();
                    // What cannot be wrapped to a narrower frame goes on in the next one that has the room.
                    FootnoteFragment? fragment = null;
                    if (TryContinueFootnoteInWidth(cursor, frames[frame].Width) is { } continued) {
                        cursor = continued;
                        fragment = FitFootnoteUnits(cursor.Note, cursor.Start, cursor.Table, height - used, clipTrailingSpacing: true);
                    }
                    if (fragment != null) {
                        fragment.Frame = frame;
                        fragments.Add(fragment);
                        started = complete + 1;
                        used += fragment.Height;
                        highest = Math.Max(highest, used);
                        if (!FootnoteFragmentContinues(fragment)) { complete++; break; }
                        cursor = new FootnoteCursor(fragment.Note, fragment.NextStart, fragment.NextTable);
                    }
                    frame++;
                    used = 0D;
                }
                if (frame == frames.Length) break;
            }
            return new FramedFootnotePlan(notes, fragments, started, complete, highest);
        }

        /// <summary>
        /// The lowest area that holds all notes, or all but the rest of the last one. Null when the notes need more than
        /// the given height, which includes the separator and the notice.
        /// </summary>
        private FramedFootnotePlan? PlanFramedFootnotes(IReadOnlyList<FootnoteCursor> notes, FootnoteFrame[] frames, double maximum, bool lastMayContinue = false, bool fill = false) {
            double separator = MeasureFootnoteUnits(pageFootnoteSeparator);
            double notice = lastMayContinue || pageReserveContinuationNoticeSpaceOnFinalPage ? MeasureFootnoteUnits(pageFootnoteContinuationNotice) : 0D;
            double high = maximum - separator - notice, low = 0D;
            if (high <= 0D) return null;
            FramedFootnotePlan best = FillFootnoteFrames(notes, frames, high);
            if (!Holds(best)) return null;
            // A single frame takes the same height however much room there is, unless the last note may be cut.
            if (!fill && (frames.Length > 1 || best.Continues)) {
                high = Math.Min(high, best.Height);
                while (high - low > .25D) {
                    double middle = (low + high) / 2D;
                    FramedFootnotePlan plan = FillFootnoteFrames(notes, frames, middle);
                    if (Holds(plan)) { best = plan; high = Math.Min(middle, plan.Height); } else low = middle;
                }
            }
            best.AreaHeight = separator + best.Height + notice;
            return best;

            bool Holds(FramedFootnotePlan plan) => lastMayContinue
                ? plan.Started == notes.Count && plan.Complete >= notes.Count - 1 : plan.Complete == notes.Count;
        }

        private void AcceptFramedFootnotes(FramedFootnotePlan plan) {
            framedFootnotes!.Notes = plan.Notes;
            pageFootnotes.Clear();
            pageFootnotes.AddRange(plan.Fragments);
            pageFootnotesContinue = plan.Continues;
            pageFootnoteHeight = plan.AreaHeight;
            foreach (FootnoteCursor cursor in plan.Notes) ScheduleFootnote(cursor.Note.Definition);
        }

        /// <summary>Adds the notes of text below the columns to the notes that the page already has.</summary>
        private bool TryReserveFramedFootnotes(IReadOnlyList<PreparedFootnote> notes, double bodyBottom, bool commit, out double reservedHeight, bool mayLeaveNotes, double clearance) {
            reservedHeight = pageFootnoteHeight;
            if (framedFootnotes!.Notes.Count == 0) SetPageFootnoteDecorations(notes[0], continued: false);
            var all = framedFootnotes.Notes.Concat(notes.Select(note => new FootnoteCursor(note, 0))).ToList();
            double maximum = bodyBottom - clearance - currentOpts.MarginBottom.ToPoints();
            FramedFootnotePlan? plan = PlanFramedFootnotes(all, framedFootnotes.Frames, maximum) ??
                PlanFramedFootnotes(all, framedFootnotes.Frames, maximum, lastMayContinue: true, fill: true);
            if (plan == null) return TryDeferFootnotes(notes, bodyBottom, commit, mayLeaveNotes, clearance, ref reservedHeight);
            reservedHeight = plan.AreaHeight;
            if (commit) AcceptFramedFootnotes(plan);
            return true;
        }

        private void SetPageFootnoteDecorations(PreparedFootnote first, bool continued) {
            pageFootnoteSeparator = continued ? first.ContinuationSeparator : first.Separator;
            pageFootnoteContinuationNotice = first.ContinuationNotice;
            pageReserveContinuationNoticeSpaceOnFinalPage = first.Definition.ReserveContinuationNoticeSpaceOnFinalPage;
        }

        /// <summary>A note wraps to the width it continues in. Content that cannot be divided again keeps its lines where they have the room.</summary>
        private FootnoteCursor ContinueFootnoteInWidth(FootnoteCursor cursor, double frameWidth) => TryContinueFootnoteInWidth(cursor, frameWidth) ??
            throw new NotSupportedException("A continued footnote cannot continue on a page with a smaller usable width. Finish the note before narrowing the page.");

        private FootnoteCursor? TryContinueFootnoteInWidth(FootnoteCursor cursor, double frameWidth) {
            PreparedFootnote note = cursor.Note;
            if (Math.Abs(note.UsableWidth - frameWidth) <= .001D) return cursor;
            if (cursor.Start == 0 && cursor.Table == null && ReferenceEquals(note.Blocks, note.Definition.Blocks))
                return new FootnoteCursor(PrepareFootnote(note.Definition, frameWidth), 0);
            if (cursor.Table != null) {
                if (ContinueFootnoteTable(cursor, frameWidth) is { } table) return table;
            } else if (GetRemainingFootnoteBlocks(cursor, note.Blocks, note.BlockStarts, note.Units.Count) is { } remaining)
                return new FootnoteCursor(PrepareFootnote(note.Definition, remaining, frameWidth), 0);
            return note.UsableWidth < frameWidth ? cursor : null;
        }

        private static List<IPdfBlock>? GetRemainingFootnoteBlocks(FootnoteCursor cursor, IReadOnlyList<IPdfBlock> blocks, List<FootnoteBlockStart> starts, int end, TableBlock? table = null) {
            PreparedFootnote note = cursor.Note;
            int block = starts.Count - 1;
            while (block > 0 && starts[block].Unit > cursor.Start) block--;
            var remaining = new List<IPdfBlock>();
            if (block + 1 < starts.Count) end = starts[block + 1].Unit;
            if (blocks[block] is FlowBlock { StaticBlocks: { Count: > 0 } children } flow && starts[block].Children is { } childStarts && (starts[block].Unit != cursor.Start || cursor.Table != null)) {
                // What is left of a group stays a group of its own, which does not keep with the blocks after it.
                if (GetRemainingFootnoteBlocks(cursor, children, childStarts, end, table) is not { } rest) return null;
                remaining.Add(new FlowBlock(rest, flow.Options, capture: null));
                block++;
            } else if (cursor.Table != null && blocks[block] is TableBlock && starts[block].Unit == cursor.Start) {
                remaining.Add(table ?? blocks[block]);
                block++;
            } else if (starts[block].Unit != cursor.Start || cursor.Table != null) {
                if (blocks[block] is not RichParagraphBlock || note.Units[cursor.Start] is not { Line: not null, Block: RichParagraphBlock paragraph }) return null;
                List<List<RichSeg>> lines = note.Units.GetRange(cursor.Start, end - cursor.Start).Select(unit => unit.Line!).ToList();
                PdfParagraphStyle style = paragraph.Style?.Clone() ?? new PdfParagraphStyle();
                style.SpacingBefore = style.FirstLineIndent = global::OfficeIMO.OfficeLength.Points(0D);
                style.AnchoredCanvas = null;
                remaining.Add(new RichParagraphBlock(BuildTextRunsFromWrappedLines(lines, 0, lines.Count), paragraph, style));
                block++;
            }
            for (; block < blocks.Count; block++) remaining.Add(blocks[block]);
            return remaining;
        }
    }
}
