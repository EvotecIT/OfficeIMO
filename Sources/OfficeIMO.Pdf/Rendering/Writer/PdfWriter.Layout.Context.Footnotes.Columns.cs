namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>In a trial of text columns, the notes that are on pages already.</summary>
        private Dictionary<PdfFootnoteDefinition, int>? earlierFootnotes;

        /// <summary>The notes found while columns are measured or laid out for trial, in the order of their references.</summary>
        private sealed class ColumnFootnotes : List<PdfFootnoteDefinition> {
            /// <summary>Notes whose reference moves to the next page only together with that of the note before.</summary>
            public HashSet<PdfFootnoteDefinition> Joined { get; } = new();
            /// <summary>Notes of the text that starts the page, after its first. That text has nowhere better to move.</summary>
            public HashSet<PdfFootnoteDefinition> Starting { get; } = new();

            /// <summary>Adds the notes of texts that each stay whole.</summary>
            public void Add(IReadOnlyList<IReadOnlyList<PdfFootnoteDefinition>> texts, bool startsPage) {
                for (int text = 0; text < texts.Count; text++) {
                    Join(texts[text], text == 0 && startsPage);
                    AddRange(texts[text]);
                }
            }

            /// <summary>Notes whose references stay together wherever they go.</summary>
            public void Join(IReadOnlyList<PdfFootnoteDefinition> notes, bool startsPage) {
                // A text can name its first note again.
                for (int index = 1; index < notes.Count; index++)
                    if (!ReferenceEquals(notes[index], notes[0]) && !Contains(notes[index])) (startsPage ? Starting : Joined).Add(notes[index]);
            }
        }

        /// <summary>Whether a text column of this page ends with notes of its own. Nothing follows them on the page.</summary>
        private bool pageHasColumnFootnotes;

        private bool StartsColumnPage(ColumnFlowScope scope) => scope.ColumnIndex == 0 && Math.Min(scope.LowestY, y) >= scope.Top - .001D;

        private bool IsFootnoteScheduled(PdfFootnoteDefinition definition) =>
            scheduledFootnotes.ContainsKey(definition) || earlierFootnotes?.ContainsKey(definition) == true;

        /// <summary>Where the text of the columns ends on this page, above its notes.</summary>
        private static double GetColumnPageBottom(ColumnFlowScope scope) => scope.ParentOptions.MarginBottom.ToPoints() + scope.NoteHeight;

        /// <summary>Whether what follows the section starts a new page because of the notes on this one.</summary>
        private bool EndsSectionPage => pageHasColumnFootnotes || pageFootnotes.Any(fragment =>
            fragment.Note.Definition is { StaysInTextColumn: true, Placement: PdfFootnotePlacement.BottomOfPage });

        /// <summary>Starts the notes of a column that has its own, with what waits from the column before.</summary>
        private void EnterColumnFootnotes(ColumnFlowScope scope) {
            footnotePageOptions = currentOpts;
            ResetPageFootnotes();
            if (continuedFootnotes.Count > 0) ContinuePageFootnotes(scope.Top);
        }

        private bool HasFootnotesToPlan(ColumnFlowScope scope) {
            while (scope.NextFootnote < scope.Footnotes.Length && IsFootnoteScheduled(scope.Footnotes[scope.NextFootnote])) scope.NextFootnote++;
            return scope.NextFootnote < scope.Footnotes.Length;
        }

        /// <summary>
        /// Chooses the notes of the page before its columns are filled, because a reference in the last column shortens the
        /// columns before it too. The notes are found by laying out the page for trial: more notes leave less text, and less
        /// text can leave a reference to the next page.
        /// </summary>
        private void PlanColumnFootnotes(ColumnFlowScope scope, ColumnBalanceContent? content, bool startsPage) {
            PdfFootnoteDefinition? heldBefore = scope.HeldFootnote;
            scope.HeldFootnote = null;
            if (scope.OwnsFootnotes) return;
            if (PdfFootnoteDefinition.AnyCreated) {
                double maximum = scope.Top - scope.ParentOptions.MarginBottom.ToPoints();
                if (startsPage) {
                    ResetPageFootnotes();
                    framedFootnotes = new FramedFootnotes(Enumerable.Range(0, scope.Widths.Length)
                        .Select(column => new FootnoteFrame(GetColumnLeft(scope, column), scope.Widths[column])).ToArray());
                    if (continuedFootnotes.Count > 0) SelectNoteColumns(continuedFootnotes[0].Note.Definition);
                    // A table row with more than text can't be wrapped again, so its note takes the whole width once more.
                    if (framedFootnotes == null || continuedFootnotes.Any(cursor => framedFootnotes.Frames.All(frame => TryContinueFootnoteInWidth(cursor, frame.Width) == null)))
                        framedFootnotes = new FramedFootnotes(new[] { new FootnoteFrame(scope.ParentOptions.MarginLeft.ToPoints(), scope.ParentWidth) });
                    if (continuedFootnotes.Count > 0) ContinueFramedFootnotes(maximum);
                }
                if (content != null && !pageFootnotesContinue && HasFootnotesToPlan(scope) && AllowsColumnTrial(scope)) {
                    framedFootnotes ??= new FramedFootnotes(new[] { new FootnoteFrame(scope.ParentOptions.MarginLeft.ToPoints(), scope.ParentWidth) }) {
                        Notes = pageFootnotes.Select(fragment => new FootnoteCursor(fragment.Note, fragment.Start, fragment.StartTable)).ToList()
                    };
                    AddColumnFootnotes(scope, content, maximum, heldBefore);
                }
            }
            scope.NoteHeight = pageFootnoteHeight;
        }

        private void ContinueFramedFootnotes(double maximum) {
            // The waiting note was wrapped for the page before, whose margins can differ.
            SetPageFootnoteDecorations(PrepareFootnote(continuedFootnotes[0].Note.Definition), continued: true);
            FootnoteFrame[] frames = framedFootnotes!.Frames;
            FramedFootnotePlan? plan = PlanFramedFootnotes(continuedFootnotes.ToList(), frames, maximum);
            if (plan == null) {
                double decorations = MeasureFootnoteUnits(pageFootnoteSeparator) + MeasureFootnoteUnits(pageFootnoteContinuationNotice);
                plan = FillFootnoteFrames(continuedFootnotes.ToList(), frames, maximum - decorations);
                if (plan.Fragments.Count == 0 && currentOpts.DefersOversizedFootnotes &&
                    FitOversizedFootnoteUnits(ContinueFootnoteInWidth(continuedFootnotes[0], frames[0].Width), maximum - decorations) is { } oversized)
                    plan = new FramedFootnotePlan(plan.Notes, new List<FootnoteFragment> { oversized }, 1, FootnoteFragmentContinues(oversized) ? 0 : 1, oversized.Height);
                if (plan.Fragments.Count == 0)
                    throw new ArgumentException("The first continued footnote fragment and its separator or notice exceed the available page body height.");
                // The notes take the page, and the text goes on below the last of them.
                plan.AreaHeight = Math.Max(maximum, plan.Height + decorations);
            }
            AcceptFramedFootnotes(plan);
        }

        private void AddColumnFootnotes(ColumnFlowScope scope, ColumnBalanceContent content, double maximum, PdfFootnoteDefinition? heldBefore) {
            ColumnBalanceContent flow = WithoutTransparentWrappers(content);
            List<ColumnBalanceUnit>? prefix = MeasureFootnotePrefix(flow, scope);
            HashSet<PdfFootnoteDefinition> joined = new(), starting = new();
            List<PdfFootnoteDefinition> found = Find(pageFootnoteHeight);
            if (found.Count == 0) return;
            SelectNoteColumns(found[0]);
            FramedFootnotes page = framedFootnotes ??= new FramedFootnotes(new[] { new FootnoteFrame(scope.ParentOptions.MarginLeft.ToPoints(), scope.ParentWidth) });
            if (page.Notes.Count == 0) SetPageFootnoteDecorations(PrepareFootnote(found[0]), continued: false);

            // The most notes that fit the page at all, and of those the ones whose text stays above them.
            int count = 0, tooMany = found.Count + 1, reorders = found.Count;
            FramedFootnotePlan? accepted = null;
            while (tooMany - count > 1) {
                int middle = tooMany == found.Count + 1 ? found.Count : (count + tooMany) / 2;
                if (Plan(middle) is not { } plan) { tooMany = middle; continue; }
                List<PdfFootnoteDefinition> above = Find(plan.AreaHeight);
                // A row that is cut names the notes of its cells in turn, but those of its first lines stay.
                if (reorders > 0 && !found.Take(above.Count).All(above.Contains)) {
                    reorders--;
                    found = above.Where(found.Contains).Concat(found.Where(note => !above.Contains(note))).ToList();
                    if (count > 0) accepted = Plan(count);
                    continue;
                }
                int kept = above.Count;
                if (kept >= middle) { accepted = plan; count = middle; continue; }
                tooMany = middle;
                // Fewer notes are lower, so all references found above these notes stay above fewer of them.
                if (kept > count && Plan(kept) is { } fewer) { accepted = fewer; count = kept; }
            }
            if (count < found.Count) {
                // The next note starts on the page when a part of it fits below its reference, and takes the room that is left.
                FootnoteCursor[] notes = Cursors(count + 1);
                if (PlanFramedFootnotes(notes, page.Frames, maximum, lastMayContinue: true) is { } least && Find(least.AreaHeight).Count > count) {
                    double low = least.AreaHeight, high = maximum;
                    while (high - low > .5D) {
                        double middle = (low + high) / 2D;
                        if (Find(middle).Count > count) low = middle;
                        else high = middle;
                    }
                    accepted = PlanFramedFootnotes(notes, page.Frames, low, lastMayContinue: true, fill: true) ?? least;
                } else if (!starting.Contains(found[count])) {
                    // Text that stays whole takes the notes that would fit along to the next page.
                    int first = count;
                    while (first > 0 && joined.Contains(found[first])) first--;
                    if (!ReferenceEquals(found[first], heldBefore)) {
                        scope.HeldFootnote = found[first];
                        if (first < count) accepted = first > 0 ? Plan(first) : null;
                    }
                }
            }
            if (accepted != null) AcceptFramedFootnotes(accepted);

            FootnoteCursor[] Cursors(int added) => page.Notes.Concat(found.Take(added).Select(note => new FootnoteCursor(PrepareFootnote(note), 0))).ToArray();
            FramedFootnotePlan? Plan(int added) => PlanFramedFootnotes(Cursors(added), page.Frames, maximum);
            List<PdfFootnoteDefinition> Find(double noteHeight) {
                var notes = new ColumnFootnotes();
                var pictures = new PictureAnchorState(pictureAnchors.Working);
                foreach (PdfCanvasAnchoredImageItem picture in scope.WrappedPictures) pictures.Working.Remove(GetPictureAnchorKey(picture));
                TryLayOutColumns(flow, prefix, scope, scope.TrialFrameOptions, scope.Top - scope.ParentOptions.MarginBottom.ToPoints() - noteHeight,
                    pictures, out _, noteHeight, notes);
                joined.UnionWith(notes.Joined);
                starting.UnionWith(notes.Starting);
                // Measured lines name their notes whether or not an earlier line did.
                return notes.Where(note => !IsFootnoteScheduled(note)).Distinct().ToList();
            }
        }

        /// <summary>A note that the page has no room for ends the page's text before its reference. Others wait for the next page.</summary>
        private bool TryReserveColumnFootnotes(ColumnFlowScope scope, List<PdfFootnoteDefinition> definitions, bool commit) {
            if (scope.IsTrial) {
                if (commit) {
                    foreach (PdfFootnoteDefinition definition in definitions) ScheduleFootnote(definition);
                    scope.TrialFootnotes?.Add(new[] { definitions }, startsPage: StartsColumnPage(scope));
                }
                return true;
            }
            if (scope.HeldFootnote is { } held && definitions.Contains(held) &&
                (pageHasBodyContent || HasPageFootnotes || Math.Min(scope.LowestY, y) < scope.Top - .001D)) return false;
            if (commit && definitions.Count > 0) {
                // A note also waits while an earlier one goes on to the next page, as in Word.
                if (!pageFootnotesContinue && !continuedFootnotes.Any(cursor => !IsOnPage(cursor))) ReportFootnotesOnLaterPage(currentOpts.MarginLeft.ToPoints(), y, width, 0D);
                DeferFootnotes(definitions.Select(definition => PrepareFootnote(definition)));
            }
            return true;
        }

        /// <summary>Remembers what follows an authored break, so that the next page can choose its notes.</summary>
        private void QueueFootnotesAfterBreak(IList<IPdfBlock> blocks, int blockIndex, bool forcePhysicalPage) {
            if (activeColumnFlow is not { IsTrial: false } scope || !HasFootnotesToPlan(scope) ||
                !forcePhysicalPage && !scope.RequiresPhysicalContinuation && scope.ColumnIndex + 1 < scope.Widths.Length || !HasColumnBalanceSequencePath(blocks, scope)) return;
            scope.PendingFootnoteContent = IncludeColumnBalanceAncestors(new ColumnBalanceContent(blocks.Skip(blockIndex + 1).ToArray()), blocks);
        }

        private List<ColumnBalanceUnit>? MeasureFootnotePrefix(ColumnBalanceContent content, ColumnFlowScope scope) {
            if (content.PrefixUnits == null && content.NestedPrefix == null) return null;
            ColumnFlowScope? previous = columnBalanceMeasurementScope;
            columnBalanceMeasurementScope = scope;
            try {
                return MeasureColumnBalanceContent(new ColumnBalanceContent(Array.Empty<IPdfBlock>(), content.PrefixUnits, content.PrefixKeepsNext, content.NestedPrefix),
                    scope, scope.Widths[0]);
            } finally { columnBalanceMeasurementScope = previous; }
        }

        // Wrappers without a look of their own are left out, so that what is left of them is laid out rather than only measured.
        private static ColumnBalanceContent WithoutTransparentWrappers(ColumnBalanceContent content) {
            if (content.NestedPrefix is not { Owner: SemanticBlock or FlowBlock { Options.KeepTogether: false } } nested) return content;
            ColumnBalanceContent inner = WithoutTransparentWrappers(nested.Content);
            return new ColumnBalanceContent(inner.Blocks.Concat(content.Blocks).ToArray(), inner.PrefixUnits, inner.PrefixKeepsNext, inner.NestedPrefix);
        }

        private static PdfFootnoteDefinition[]? GetLineFootnotes(IEnumerable<List<RichSeg>> lines) {
            if (!PdfFootnoteDefinition.AnyCreated) return null;
            PdfFootnoteDefinition[] notes = lines.SelectMany(line => line).Select(segment => segment.FootnoteReference).OfType<PdfFootnoteDefinition>().ToArray();
            return notes.Length == 0 ? null : notes;
        }

        private static PdfFootnoteDefinition[]? GetBlockFootnotes(IPdfBlock block) =>
            PdfFootnoteDefinition.AnyCreated && PdfFootnoteTraversal.References(block).Distinct().ToArray() is { Length: > 0 } notes ? notes : null;

        /// <summary>The notes of a unit and of the units in it, in their order. Text without notes counts too.</summary>
        private static IEnumerable<PdfFootnoteDefinition[]> GetUnitFootnotes(ColumnBalanceUnit unit) {
            if (unit.RowFragment is { } fragment) return new[] { fragment.Footnotes.ToArray() };
            if ((unit.Container?.Units ?? unit.Paragraph?.Units) is { } inner) return inner.SelectMany(GetUnitFootnotes);
            return unit.NoteGroups ?? new[] { Array.Empty<PdfFootnoteDefinition>() };
        }

        private PdfFootnoteDefinition[]? GetRowFootnotes(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows, double[] widths, double gap, int first, int last, int columns) {
            if (!PdfFootnoteDefinition.AnyCreated) return null;
            if (last < first) return null;
            PdfFootnoteDefinition[] notes = Enumerable.Range(first, last - first + 1).SelectMany(row => GetTableCellLayouts(table, row, columns)
                .Where(TableCellHasFootnotes).SelectMany(cell => GetMeasuredCellFootnotes(style, rows, widths, gap, row, cell, 0, rows.LineCounts[row], rows.Heights[row])))
                .Distinct().ToArray();
            return notes.Length == 0 ? null : notes;
        }

        /// <summary>The notes of the lines that the cell shows when it is painted in a row of this height.</summary>
        private IEnumerable<PdfFootnoteDefinition> GetMeasuredCellFootnotes(PdfTableStyle style, PreparedFlowTableRows rows, double[] widths, double gap,
            int row, TableCellLayout cell, int start, int count, double height) {
            TableCellTextLayout lines = rows.Lines[row][cell.Column];
            // A merged cell shows its text over several rows, whose cuts are not known yet.
            IEnumerable<RichSeg> segments = cell.RowSpan > 1 ? lines.Lines.SelectMany(line => line)
                : GetFlowTableCellFootnoteSegments(style, cell, lines, row, start, count, 0D, 0D, GetTableCellWidth(widths, cell.Column, cell.ColumnSpan, gap), height,
                    rows.Sizes[row], rows.Leadings[row], rows.RunFontSizeScales[row], rows.Bold[row]);
            return segments.Select(segment => segment.FootnoteReference).OfType<PdfFootnoteDefinition>();
        }
    }
}
