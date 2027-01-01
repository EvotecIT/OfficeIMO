namespace OfficeIMO.Pdf;

/// <summary>Canonical native and OCR table-evidence stage.</summary>
internal sealed class PdfAdvancedTableDetectionStage : IPdfTableDetectionStage {
    public IReadOnlyList<PdfUnderstandingTableCandidate> DetectTables(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingLine> lines) =>
        DetectTables(context, lines, probingOutsideTaggedTables: false);

    internal static bool HasTableOutsideTags(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingLine> lines) =>
        DetectTables(context, lines, probingOutsideTaggedTables: true).Count > 0;

    private static IReadOnlyList<PdfUnderstandingTableCandidate> DetectTables(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingLine> lines,
        bool probingOutsideTaggedTables) {
        if (lines.Count == 0) return Array.Empty<PdfUnderstandingTableCandidate>();

        var result = new List<PdfUnderstandingTableCandidate>();
        List<TextLayoutEngine.TextLine> nativeLines = BuildNativeTableLines(context, lines);
        if (nativeLines.Count > 0) AddNativeCandidates(context, lines, nativeLines, result, probingOutsideTaggedTables);
        if (result.Count > 0) {
            bool[] running = PdfAdvancedUnderstandingStages.FindRunningText(context, lines);
            List<PdfAdvancedUnderstandingStages.ColumnGutter> gutters = PdfAdvancedUnderstandingStages.FindColumnGutters(context, lines, running);
            result.RemoveAll(table => PdfAdvancedUnderstandingStages.IsAccidentalTable(context, table, lines, running, gutters));
        }
        AddOcrCandidates(context, lines, result);
        return result.Count == 0 ? Array.Empty<PdfUnderstandingTableCandidate>() : result.AsReadOnly();
    }

    private static void AddNativeCandidates(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingLine> understandingLines,
        List<TextLayoutEngine.TextLine> nativeLines,
        List<PdfUnderstandingTableCandidate> result,
        bool probingOutsideTaggedTables) {
        List<PdfStructuredTable> tables;
        if (probingOutsideTaggedTables && TableDetector.HasOnlyContiguousBaselines(nativeLines, context)) {
            tables = new List<PdfStructuredTable>();
        } else {
            List<List<TextLayoutEngine.TextLine>> bands = TextLayoutEngine.BandLines(
                nativeLines,
                context.LayoutOptions.ToEngineOptions(),
                context.ConsumeWorkCallback,
                context.CancellationCheck);
            tables = TableDetector.DetectTablesFromBands(
                bands,
                context.Height,
                context.ConsumeWorkCallback,
                context.CancellationCheck);
        }
        IReadOnlyList<PdfTableRuling> rulings;
        IReadOnlyList<PdfTableRuling> latticeRulings;
        bool canRefineExistingGeometry;
        try {
            if (context.SkipPaintedBorders) {
                rulings = context.Page.GetTableRulings(context, out canRefineExistingGeometry);
                latticeRulings = Array.Empty<PdfTableRuling>();
            } else {
                rulings = context.Page.GetTableRulings(context, out canRefineExistingGeometry, out latticeRulings);
            }
        } catch (PdfUnsupportedTextMappingException) when (context.InspectionTextRecovery?.FirstMappingFailure is not null) {
            // Text-derived candidates remain available when the optional paint pass cannot resolve widths.
            context.ThrowIfCancellationRequested();
            rulings = Array.Empty<PdfTableRuling>();
            latticeRulings = Array.Empty<PdfTableRuling>();
            canRefineExistingGeometry = false;
        }
        // Reading the rules also collected what the page fills.
        if (tables.Count > 0 && context.ReadingFrame is null && context.Page.GetCollectedTablePaint() is { } paint)
            tables.RemoveAll(table => TableDetector.HoldsBarValues(table, paint.Fills, context));
        var candidates = new PdfPageTableCandidates(context, nativeLines, rulings, latticeRulings, canRefineExistingGeometry);
        if (rulings.Count > 0) {
            foreach (PdfStructuredTable ruled in TableDetector.RecoverClosedRulingTables(candidates)) {
                context.ConsumeWork();
                ReconcileClosedGrid(tables, ruled, context);
            }
        }
        if (latticeRulings.Count > 0) {
            // Merged into a copy, so running out of the border budget part way leaves the text tables as they were.
            var merged = new List<PdfStructuredTable>(tables);
            try {
                using (context.UseBorderBudget()) {
                    List<PdfStructuredTable> lattices = context.DrawsNoGrid ? new List<PdfStructuredTable>() : TableDetector.RecoverRulingLatticeTables(candidates);
                    int grids = lattices.Count;
                    lattices.AddRange(TableDetector.RecoverRuleFramedTables(candidates, lattices));
                    HashSet<PdfTextSpan>? gridRuns = CollectGridRuns(lattices.Where((lattice, index) => index < grids || !lattice.HasOpenDividers || !OverlapsGrid(lattice, lattices, grids, context)).ToList(), context);
                    for (int index = 0; index < lattices.Count; index++) {
                        context.ConsumeWork();
                        // A grid tells more than the rules it has in common with a frame.
                        if (index >= grids && IsReadAsGrid(lattices[index], lattices, grids, context)) continue;
                        ReconcileLattice(merged, lattices[index], allowAdjacentProse: lattices.Count == 1, grids, framed: index >= grids, gridRuns, lattices, context);
                    }
                }
                tables = merged;
            } catch (OfficeLimitExceededException) when (context.IsBorderBudgetExhausted) {
                context.SkippedTableBorders = true;
            }
        }
        JoinLeaderRows(tables, nativeLines, context);
        TableDetector.AttachGroupHeadings(tables, nativeLines, context);
        TableDetector.VerifyTextTables(tables, candidates);
        TableDetector.GrowPlainTables(tables, candidates);
        result.Capacity = tables.Count;
        List<PdfUnderstandingWord>? ownedWords = null;
        HashSet<PdfTextSpan>? ownedRuns = null;
        foreach (PdfStructuredTable table in tables) {
            context.ConsumeWork();
            bool ruledGrid = table.Kind == "closed-ruling-cells" ||
                canRefineExistingGeometry && rulings.Count > 0 && TableDetector.TryRefineClosedRulingGrid(table, candidates);
            ContentStructureExtractor.NormalizeDetectedTable(table);
            if (table.Columns.Count < 2 || table.SourceRuns.Count == 0) continue;

            // One set serves every table on the page in turn.
            if (ownedRuns is null) ownedRuns = new HashSet<PdfTextSpan>();
            else ownedRuns.Clear();
            for (int runIndex = 0; runIndex < table.SourceRuns.Count; runIndex++) {
                context.ConsumeWork();
                ownedRuns.Add(table.SourceRuns[runIndex]);
            }
            var matchedLines = new List<PdfUnderstandingLine>();
            for (int lineIndex = 0; lineIndex < understandingLines.Count; lineIndex++) {
                context.ConsumeWork();
                PdfUnderstandingLine line = understandingLines[lineIndex];
                if (line.SourceKind != PdfLogicalContentSourceKind.Native) continue;
                ownedWords?.Clear();
                for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                    PdfUnderstandingWord word = line.Words[wordIndex];
                    IReadOnlyList<PdfTextSpan> sourceRuns = word.SourceRuns;
                    bool owned = false;
                    for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                        context.ConsumeWork();
                        if (!ownedRuns.Contains(sourceRuns[runIndex])) continue;
                        owned = true;
                        break;
                    }
                    if (owned) (ownedWords ??= new List<PdfUnderstandingWord>()).Add(word);
                }
                // CreateLineSubset either returns the original line or snapshots its words.
                if (ownedWords is { Count: > 0 }) {
                    matchedLines.Add(PdfAdvancedUnderstandingStages.CreateLineSubset(
                        context,
                        line,
                        ownedWords));
                }
            }
            PdfUnderstandingLine[] sourceLines = PdfAdvancedUnderstandingStages.CopyAndSort(
                context,
                matchedLines,
                static (first, second) => {
                    int baseline = second.BaselineY.CompareTo(first.BaselineY);
                    return baseline != 0 ? baseline : first.XStart.CompareTo(second.XStart);
                });
            if (sourceLines.Length == 0 ||
                (sourceLines.Length < 2 && !string.Equals(table.Kind, "leaders", StringComparison.Ordinal))) continue;

            PdfReadingDirection direction = PdfTextDirectionAnalysis.Resolve(context.LayoutOptions.ReadingDirection,
                sourceLines.Select(static line => line.Text));
            if (direction == PdfReadingDirection.RightToLeft && !string.Equals(table.Kind, "leaders", StringComparison.Ordinal)) {
                context.ConsumeWork(table.Columns.Count + table.Rows.Sum(static row => (long)row.Length));
                table.ReverseColumns();
            }

            double confidence = PdfInference.Clamp(sourceLines.Average(static line => line.Confidence));
            var evidence = new List<PdfInferenceEvidence> {
                new PdfInferenceEvidence(
                    "table-aligned-geometry",
                    "Repeated column geometry and row alignment form a bounded table candidate.",
                    0.9D)
            };
            if (ruledGrid) evidence.Add(new PdfInferenceEvidence(
                "table-closed-ruling-grid",
                "A unique closed grid of fully visible straight rulings agrees with every recovered cell and source run.",
                0.95D));
            if (table.Kind == "ruling-lattice") evidence.Add(new PdfInferenceEvidence(
                "table-ruling-lattice",
                "Connected visible rules bound every recovered column and row.",
                0.9D));
            if (TableDetector.HasDistinctEmphasizedHeader(sourceLines)) {
                evidence.Add(new PdfInferenceEvidence(
                    "table-header-emphasis",
                    "The first row has a distinct emphasized font profile relative to the body rows.",
                    0.9D));
            } else if (context.InferTableHeaderFromColumnTypes &&
                !string.Equals(table.Kind, "leaders", StringComparison.Ordinal) &&
                PdfLogicalTableAnalysis.CountTypedColumnHeaderRows(table.Rows, table.Columns.Count) > 0) {
                evidence.Add(PdfLogicalTableAnalysis.TypedColumnHeaderEvidence());
            }
            result.Add(PdfUnderstandingTableCandidate.FromStructured(
                table,
                sourceLines,
                confidence,
                evidence,
                context.ConsumeWorkCallback,
                context.CancellationCheck));
        }
    }

    /// <summary>Joins rows with dot leaders that follow each other and end at one margin. Each was read as a table of its own.</summary>
    private static void JoinLeaderRows(List<PdfStructuredTable> tables, List<TextLayoutEngine.TextLine> lines, PdfUnderstandingPageContext context) {
        PdfStructuredTable? above = null;
        for (int index = 0; index < tables.Count; index++) {
            context.ConsumeWork();
            PdfStructuredTable table = tables[index];
            if (table.Kind != "leaders" || table.Columns.Count != 2 || table.SourceRuns.Count == 0) continue;
            if (above is null || !Follows(above, table)) {
                above = table;
                continue;
            }
            above.YBottom = table.YBottom;
            above.MutableRows.AddRange(table.Rows);
            for (int column = 0; column < 2; column++) {
                above.MutableColumns[column].From = Math.Min(above.Columns[column].From, table.Columns[column].From);
                above.MutableColumns[column].To = Math.Max(above.Columns[column].To, table.Columns[column].To);
            }
            above.SourceRuns = above.SourceRuns.Concat(table.SourceRuns).Distinct().ToArray();
            tables.RemoveAt(index--);
        }

        bool Follows(PdfStructuredTable first, PdfStructuredTable second) {
            double size = second.SourceRuns.Max(static run => run.FontSize);
            double gap = first.YBottom - second.YTop;
            if (gap <= 0D || gap > size * 3D || Math.Abs(first.Columns[1].To - second.Columns[1].To) > size) return false;
            context.ConsumeWork(lines.Count);
            return !lines.Exists(line => line.Y < first.YBottom - 0.5D && line.Y > second.YTop + 0.5D &&
                line.XStart < second.Columns[1].To && line.XEnd > second.Columns[0].From);
        }
    }

    private static void ReconcileClosedGrid(List<PdfStructuredTable> tables, PdfStructuredTable ruled, PdfUnderstandingPageContext context) {
        HashSet<PdfTextSpan> ruledRuns = t_reconciledGridRuns ??= new HashSet<PdfTextSpan>();
        try {
            ReconcileClosedGrid(tables, ruled, ruledRuns, context);
        } finally {
            ruledRuns.Clear();
        }
    }

    private static void ReconcileClosedGrid(List<PdfStructuredTable> tables, PdfStructuredTable ruled, HashSet<PdfTextSpan> ruledRuns,
        PdfUnderstandingPageContext context) {
        foreach (PdfTextSpan run in ruled.SourceRuns) {
            context.ConsumeWork();
            if (!run.IsArtifactContent && !string.IsNullOrWhiteSpace(run.Text)) ruledRuns.Add(run);
        }
        var covered = new List<PdfStructuredTable>();
        foreach (PdfStructuredTable table in tables) {
            context.ConsumeWork();
            bool hasShared = false, hasUnowned = false;
            foreach (PdfTextSpan run in table.SourceRuns) {
                context.ConsumeWork();
                if (run.IsArtifactContent || string.IsNullOrWhiteSpace(run.Text)) continue;
                if (ruledRuns.Contains(run)) hasShared = true;
                else hasUnowned = true;
            }
            if (!hasShared) continue;
            // Partial ownership cannot prove that either candidate can be removed.
            if (hasUnowned || table.Kind == "closed-ruling-cells") return;
            covered.Add(table);
        }
        if (covered.Count == 1 && HasEquivalentGridProjection(covered[0], ruled, ruledRuns.Count, context)) {
            // The existing table already reconstructs these cells. Only ordinary
            // stroke evidence can refine its established column geometry.
            return;
        }
        foreach (PdfStructuredTable table in covered) tables.Remove(table);
        tables.Add(ruled);
    }

    private static bool IsReadAsGrid(PdfStructuredTable frame, List<PdfStructuredTable> lattices, int grids, PdfUnderstandingPageContext context) =>
        FindGrids(frame, lattices, grids, context).Any(grid => ReachesAcross(grid, frame) && grid.Columns.Count >= frame.Columns.Count && grid.Rows.Count + 1 >= frame.Rows.Count);

    private static bool ReachesAcross(PdfStructuredTable grid, PdfStructuredTable frame) {
        double left = frame.Columns[0].From, right = frame.Columns[frame.Columns.Count - 1].To;
        return Math.Min(right, grid.Columns[grid.Columns.Count - 1].To) - Math.Max(left, grid.Columns[0].From) >= (right - left) * 0.9D;
    }

    private static bool OverlapsGrid(PdfStructuredTable frame, List<PdfStructuredTable> lattices, int grids, PdfUnderstandingPageContext context) =>
        FindGrids(frame, lattices, grids, context).Any();

    // The closed grids, which come first, with their middle between the outer rules of a frame.
    private static IEnumerable<PdfStructuredTable> FindGrids(PdfStructuredTable frame, List<PdfStructuredTable> lattices, int grids, PdfUnderstandingPageContext context) {
        double left = frame.Columns[0].From, right = frame.Columns[frame.Columns.Count - 1].To;
        for (int index = 0; index < grids; index++) {
            context.ConsumeWork();
            PdfStructuredTable grid = lattices[index];
            double middle = (grid.YTop + grid.YBottom) / 2D;
            if (middle < frame.YTop && middle > frame.YBottom && grid.Columns[0].From < right && grid.Columns[grid.Columns.Count - 1].To > left) yield return grid;
        }
    }

    // The rows of a table between the edges of another, which are never more than its lines there.
    private static int CountRowsInside(PdfStructuredTable table, PdfStructuredTable within, PdfUnderstandingPageContext context) {
        context.ConsumeWork(table.SourceLines.Count + 1L);
        return Math.Min(table.Rows.Count, table.SourceLines.Count(line => line.Y <= within.YTop && line.Y >= within.YBottom));
    }

    /// <summary>
    /// A drawn grid outranks tables inferred from text alignment: those sharing its runs give way to it.
    /// A grid that overlaps a closed-grid table or another grid is left out instead.
    /// </summary>
    private static void ReconcileLattice(List<PdfStructuredTable> tables, PdfStructuredTable lattice,
        bool allowAdjacentProse, int grids, bool framed, HashSet<PdfTextSpan>? gridRuns, List<PdfStructuredTable>? frames, PdfUnderstandingPageContext context) {
        HashSet<PdfTextSpan> latticeRuns = t_reconciledGridRuns ??= new HashSet<PdfTextSpan>();
        try {
            ReconcileLattice(tables, lattice, allowAdjacentProse, grids, framed, latticeRuns, gridRuns, frames, context);
        } finally {
            latticeRuns.Clear();
        }
    }

    private static void ReconcileLattice(List<PdfStructuredTable> tables, PdfStructuredTable lattice,
        bool allowAdjacentProse, int grids, bool framed, HashSet<PdfTextSpan> latticeRuns, HashSet<PdfTextSpan>? gridRuns, List<PdfStructuredTable>? frames, PdfUnderstandingPageContext context) {
        foreach (PdfTextSpan run in lattice.SourceRuns) {
            context.ConsumeWork();
            latticeRuns.Add(run);
        }
        var covered = new List<PdfStructuredTable>();
        foreach (PdfStructuredTable table in tables) {
            context.ConsumeWork();
            bool shared = false;
            foreach (PdfTextSpan run in table.SourceRuns) {
                context.ConsumeWork();
                if (latticeRuns.Contains(run)) { shared = true; break; }
            }
            if (!shared) continue;
            if (table.Kind is "closed-ruling-cells" or "ruling-lattice") return;
            covered.Add(table);
        }
        double left = lattice.Columns[0].From, right = lattice.Columns[lattice.Columns.Count - 1].To;
        // Rules across a table say nothing of its columns, so a table that tells more of them apart stands. Two framed tables
        // side by side are read as one by their text, whose columns in the other frame do not count.
        if (framed && covered.Exists(table => IsAsWide(table) && table.Columns.Count > lattice.Columns.Count &&
            (CountColumnsInside(table, lattice) > lattice.Columns.Count || !IsFramedBeside(table, lattice, latticeRuns, frames!, context)))) return;
        // A frame that begins without the names of its columns can go on with the table above it.
        bool standsAlone = !framed || TableDetector.NamesColumns(lattice);
        if (!standsAlone && covered.Exists(table => IsAsWide(table) && table.Columns.Count >= lattice.Columns.Count && TableDetector.HoldsMoreFigureRows(table, lattice))) return;
        // Dividers and rules only confirm columns, so a text table with these columns and more rows stands as well.
        if (lattice.HasOpenDividers && covered.Exists(table => IsAsWide(table) && table.Columns.Count >= lattice.Columns.Count && CountRowsInside(table, lattice, context) > lattice.Rows.Count)) return;
        // A few rows between two rules of a larger table are no table of their own.
        if (framed && covered.Count == 0 && lattice.Rows.Count <= 4 && tables.Exists(table => table.Rows.Count > lattice.Rows.Count && table.Columns.Count > 1 &&
            table.YTop >= lattice.YTop && table.YBottom <= lattice.YBottom &&
            Math.Min(table.Columns[table.Columns.Count - 1].To, lattice.Columns[lattice.Columns.Count - 1].To) - Math.Max(table.Columns[0].From, lattice.Columns[0].From) >
            (lattice.Columns[lattice.Columns.Count - 1].To - lattice.Columns[0].From) * 0.5D)) return;
        if (covered.Count == 1 && HasEquivalentGridProjection(covered[0], lattice, latticeRuns.Count, context)) {
            covered[0].SetCellSpans(lattice.GetCellSpans());
            return;
        }
        // Text a covering table places inside the grid that the grid itself could not place is an assignment
        // conflict; the text-aligned table stands.
        // The text beside or below this frame that other frames hold.
        HashSet<PdfTextSpan>? framedRuns = null;
        if (framed && standsAlone && covered.Count > 0) {
            framedRuns = new HashSet<PdfTextSpan>();
            foreach (PdfStructuredTable frame in frames!) {
                if (ReferenceEquals(frame, lattice) || !TableDetector.NamesColumns(frame)) continue;
                context.ConsumeWork(frame.SourceRuns.Count + 1L);
                framedRuns.UnionWith(frame.SourceRuns);
            }
        }
        foreach (PdfStructuredTable table in covered) {
            foreach (PdfTextSpan run in table.SourceRuns) {
                context.ConsumeWork();
                if (run.IsArtifactContent || string.IsNullOrWhiteSpace(run.Text) || latticeRuns.Contains(run)) continue;
                if (run.X >= left && run.X <= right && run.Y <= lattice.YTop && run.Y >= lattice.YBottom) return;
            }
            // A text table that carries on past the grid with rows of its own (ruled header rows, unruled body
            // rows) would lose them if the grid replaced it.
            int outsideRows = 0, outsideFigureRows = 0;
            bool? columnBeside = null;
            bool? gridBeside = null;
            HashSet<PdfTextSpan>? joinedRuns = framed || frames is null ? null : CollectJoinedRuns(table, lattice, frames, grids, context);
            bool[]? columnsWithGridText = null;
            foreach (TextLayoutEngine.TextLine line in table.SourceLines) {
                context.ConsumeWork();
                // A standalone grid may inherit a column with prose beside it. Lines spanning columns or
                // filling an unruled column still protect the text table, as do lines on pages with rival grids.
                if (allowAdjacentProse && line.Y <= lattice.YTop && line.Y >= lattice.YBottom &&
                    (line.XEnd <= left || line.XStart >= right) &&
                    IsDisjointLineInGridColumn(table, line, latticeRuns, context, ref columnsWithGridText)) continue;
                bool owned = false;
                foreach (PdfTextSpan run in line.Spans) {
                    if (latticeRuns.Contains(run) || standsAlone && (gridRuns?.Contains(run) == true || framedRuns?.Contains(run) == true)) { owned = true; break; }
                }
                // Rules across the whole width bound their table, so only figures in its columns can be rows outside of them.
                if (framed) {
                    if (!owned && (line.Y > lattice.YTop || line.Y < lattice.YBottom) && CountColumns(lattice, line, lattice, context) > 1 &&
                        IsFigureOutsideRows(lattice, lattice, line)) return;
                    // Nor do rows of figures with their labels end where a few of the rules do.
                    if (!owned && table.Columns.Count >= lattice.Columns.Count && (line.Y > lattice.YTop || line.Y < lattice.YBottom) &&
                        line.Spans.Count(run => run.X > lattice.Columns[0].To && run.X < right && TableDetector.IsTabularValue(run.Text)) > 1 && ++outsideFigureRows > 1) return;
                    continue;
                }
                // A caption or a heading beside a closed grid is no row of it. A figure in a later column, such as a total, is.
                // Neither are the captions or notes of several grids side by side, which share a line.
                if (!owned && lattice.HasClosedCells && CountOutsideColumns(line) < 2 && !IsFigureOutsideRows(table, lattice, line) &&
                    !(columnBeside ??= HasColumnBeside(table, lattice, latticeRuns, gridRuns, context))) continue;
                // The headings between two grids below each other, which the text joins, are no rows either.
                if (!owned && joinedRuns is not null && (line.Spans.Any(joinedRuns.Contains) || CountColumns(table, line, table, context) < 2)) continue;
                if (!owned && line.Spans.Count > 0 && ++outsideRows >= 2) return;
            }

            int CountOutsideColumns(TextLayoutEngine.TextLine line) {
                if (gridBeside ??= HasGridBeside(table, lattice, latticeRuns, gridRuns, context)) {
                    int own = CountColumns(table, line, lattice, context);
                    if (own > 0) return own;
                }
                // A line that passes this grid by can be a row below the other one.
                return CountColumns(table, line, table, context);
            }
        }
        foreach (PdfStructuredTable table in covered) tables.Remove(table);
        tables.Add(lattice);

        bool IsAsWide(PdfStructuredTable table) => table.Columns.Count > 0 &&
            Math.Min(right, table.Columns[table.Columns.Count - 1].To) - Math.Max(left, table.Columns[0].From) > (right - left) * 0.7D;
    }

    private static int CountColumnsInside(PdfStructuredTable table, PdfStructuredTable lattice) {
        double left = lattice.Columns[0].From, right = lattice.Columns[lattice.Columns.Count - 1].To;
        return table.Columns.Count(column => column.From + column.To > left * 2D && column.From + column.To < right * 2D);
    }

    /// <summary>Whether nearly all the figures a table holds beside a frame, between its first and last rule, stands in other frames.</summary>
    private static bool IsFramedBeside(PdfStructuredTable table, PdfStructuredTable lattice, HashSet<PdfTextSpan> latticeRuns,
        List<PdfStructuredTable> frames, PdfUnderstandingPageContext context) {
        // Frames around groups of columns belong to one table, whose rows only the first of them names.
        if (frames.Exists(frame => frame.YTop > lattice.YBottom && frame.YBottom < lattice.YTop &&
            frame.Rows.Count(static row => row.Length > 0 && PdfUnicodeScalarAnalysis.ContainsLetter(row[0])) * 2 < frame.Rows.Count)) return false;
        var framedRuns = new HashSet<PdfTextSpan>();
        foreach (PdfStructuredTable frame in frames) {
            if (ReferenceEquals(frame, lattice)) continue;
            context.ConsumeWork(frame.SourceRuns.Count + 1L);
            framedRuns.UnionWith(frame.SourceRuns);
        }
        int beside = 0, framed = 0;
        foreach (PdfTextSpan run in table.SourceRuns) {
            context.ConsumeWork();
            // Prose between two tables belongs to neither.
            if (latticeRuns.Contains(run) || run.Y > lattice.YTop || run.Y < lattice.YBottom || !TableDetector.IsTabularValue(run.Text)) continue;
            beside++;
            if (framedRuns.Contains(run)) framed++;
        }
        return framed > 0 && framed * 50 >= beside * 49;
    }

    /// <summary>
    /// The text of every closed grid on a page with several. A text table joining two of them loses no rows to either.
    /// </summary>
    private static HashSet<PdfTextSpan>? CollectGridRuns(List<PdfStructuredTable> lattices, PdfUnderstandingPageContext context) {
        if (lattices.Count < 2) return null;
        var runs = new HashSet<PdfTextSpan>();
        foreach (PdfStructuredTable lattice in lattices) {
            if (!lattice.HasClosedCells) continue;
            context.ConsumeWork(lattice.SourceRuns.Count);
            foreach (PdfTextSpan run in lattice.SourceRuns) runs.Add(run);
        }
        return runs;
    }

    private static bool IsDisjointLineInGridColumn(PdfStructuredTable table, TextLayoutEngine.TextLine line,
        HashSet<PdfTextSpan> latticeRuns, PdfUnderstandingPageContext context, ref bool[]? columnsWithGridText) {
        List<PdfStructuredTableColumn> columns = table.MutableColumns;
        int column = FindColumnStartingAtOrBefore(columns, line.XStart);
        if (column + 1 < columns.Count && columns[column + 1].From < line.XEnd) return false;

        if (columnsWithGridText is null) {
            columnsWithGridText = new bool[columns.Count];
            foreach (PdfTextSpan run in table.SourceRuns) {
                context.ConsumeWork();
                if (latticeRuns.Contains(run)) columnsWithGridText[FindColumnStartingAtOrBefore(columns, run.X)] = true;
            }
        }
        return columnsWithGridText[column];
    }

    /// <summary>Whether a text table goes on beside at least half of a grid's rows: a column whose rules are missing.</summary>
    private static bool HasColumnBeside(PdfStructuredTable table, PdfStructuredTable lattice, HashSet<PdfTextSpan> latticeRuns,
        HashSet<PdfTextSpan>? gridRuns, PdfUnderstandingPageContext context) {
        double left = lattice.Columns[0].From, right = lattice.Columns[lattice.Columns.Count - 1].To;
        var baselines = new HashSet<double>();
        foreach (PdfTextSpan run in table.SourceRuns) {
            context.ConsumeWork();
            if ((run.X < left || run.X > right) && run.Y <= lattice.YTop && run.Y >= lattice.YBottom &&
                !string.IsNullOrWhiteSpace(run.Text) && !latticeRuns.Contains(run) && gridRuns?.Contains(run) != true) baselines.Add(Math.Round(run.Y));
        }
        return baselines.Count * 2 >= lattice.Rows.Count;
    }

    private static bool IsFigureOutsideRows(PdfStructuredTable table, PdfStructuredTable lattice, TextLayoutEngine.TextLine line) =>
        (line.Y > lattice.YTop || line.Y < lattice.YBottom) && FindColumnStartingAtOrBefore(table.MutableColumns, line.XStart) > 0 &&
        TableDetector.IsTabularValue(line.Text);

    /// <summary>Whether a text table joins a grid with the text of another one beside most of its rows.</summary>
    private static bool HasGridBeside(PdfStructuredTable table, PdfStructuredTable lattice, HashSet<PdfTextSpan> latticeRuns,
        HashSet<PdfTextSpan>? gridRuns, PdfUnderstandingPageContext context) {
        if (gridRuns is null) return false;
        double left = lattice.Columns[0].From, right = lattice.Columns[lattice.Columns.Count - 1].To;
        var baselines = new HashSet<double>();
        foreach (PdfTextSpan run in table.SourceRuns) {
            context.ConsumeWork();
            if ((run.X < left || run.X > right) && run.Y <= lattice.YTop && run.Y >= lattice.YBottom &&
                gridRuns.Contains(run) && !latticeRuns.Contains(run)) baselines.Add(Math.Round(run.Y));
        }
        return baselines.Count * 2 >= lattice.Rows.Count;
    }

    /// <summary>The text of the other grids above or below this one that a text table holds rows of, or null without any.</summary>
    private static HashSet<PdfTextSpan>? CollectJoinedRuns(PdfStructuredTable table, PdfStructuredTable lattice, List<PdfStructuredTable> lattices, int grids,
        PdfUnderstandingPageContext context) {
        HashSet<PdfTextSpan>? runs = null;
        int rows = lattice.Rows.Count;
        for (int index = 0; index < grids; index++) {
            context.ConsumeWork();
            PdfStructuredTable grid = lattices[index];
            if (ReferenceEquals(grid, lattice) || grid.YTop > lattice.YBottom && grid.YBottom < lattice.YTop || grid.YBottom > table.YTop || grid.YTop < table.YBottom) continue;
            context.ConsumeWork(grid.SourceRuns.Count + table.SourceRuns.Count + 1L);
            var own = new HashSet<PdfTextSpan>(grid.SourceRuns);
            if (table.SourceRuns.Where(own.Contains).Select(static run => Math.Round(run.Y)).Distinct().Take(2).Count() < 2) continue;
            if (runs is null) runs = own;
            else runs.UnionWith(own);
            rows += grid.Rows.Count;
        }
        // Grids around groups of rows tell less than the text table does.
        return table.Rows.Count * 2 > rows * 3 + 1 ? null : runs;
    }

    // Counts the columns a line has text in, as far as the given table reaches.
    private static int CountColumns(PdfStructuredTable table, TextLayoutEngine.TextLine line, PdfStructuredTable within, PdfUnderstandingPageContext context) {
        double left = within.Columns[0].From, right = within.Columns[within.Columns.Count - 1].To;
        int columns = 0, last = -1;
        double end = double.MinValue;
        foreach (PdfTextSpan run in line.Spans) {
            context.ConsumeWork();
            if (string.IsNullOrWhiteSpace(run.Text) || !ReferenceEquals(within, table) && (run.X < left || run.X > right)) continue;
            int column = FindColumnStartingAtOrBefore(table.MutableColumns, run.X);
            // A sentence written in several runs is one text, whichever columns its words start in.
            if (column != last && run.X - end > run.FontSize) columns++;
            last = column;
            end = Math.Max(end, run.X + run.LogicalLayoutAdvance);
        }
        return columns;
    }

    private static int FindColumnStartingAtOrBefore(List<PdfStructuredTableColumn> columns, double x) {
        int column = 0;
        while (column + 1 < columns.Count && columns[column + 1].From <= x) column++;
        return column;
    }

    private static bool HasEquivalentGridProjection(PdfStructuredTable table, PdfStructuredTable ruled, int ruledRunCount,
        PdfUnderstandingPageContext context) {
        if (table.Rows.Count != ruled.Rows.Count || table.Columns.Count != ruled.Columns.Count) return false;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            string[] textCells = table.Rows[rowIndex];
            string[] ruledCells = ruled.Rows[rowIndex];
            context.ConsumeWork(1L + textCells.Length);
            if (!textCells.SequenceEqual(ruledCells, StringComparer.Ordinal)) return false;
        }

        // The caller has already proven this is a subset. An equal unique run
        // count therefore proves the two projections own the same visible text.
        // The set is not kept past this call, so one per thread serves every comparison.
        HashSet<PdfTextSpan> textRuns = t_equivalentGridRuns ??= new HashSet<PdfTextSpan>();
        try {
            foreach (PdfTextSpan run in table.SourceRuns) {
                context.ConsumeWork();
                if (!run.IsArtifactContent && !string.IsNullOrWhiteSpace(run.Text)) textRuns.Add(run);
            }
            return textRuns.Count == ruledRunCount;
        } finally {
            textRuns.Clear();
        }
    }

    [ThreadStatic] private static HashSet<PdfTextSpan>? t_equivalentGridRuns;
    // The runs of the grid being reconciled; cleared after each reconciliation, so one per thread serves every grid.
    [ThreadStatic] private static HashSet<PdfTextSpan>? t_reconciledGridRuns;

    private static void AddOcrCandidates(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingLine> lines,
        List<PdfUnderstandingTableCandidate> result) {
        IReadOnlyList<PdfUnderstandingTableCandidate> ocrCandidates =
            PdfOcrTableEvidenceDetector.Detect(context, lines, context.MaxTableCandidatesPerPage);
        if (ocrCandidates.Count == 0) return;

        IReadOnlyList<PdfUnderstandingTableCandidate> reconciled =
            PdfUnderstandingTableCandidateReconciler.Reconcile(
                context,
                result,
                ocrCandidates);
        if (reconciled.Count > context.MaxTableCandidatesPerPage) {
                throw PdfReadLimit.Exceeded(
                    nameof(context.MaxTableCandidatesPerPage),
                    context.MaxTableCandidatesPerPage,
                    reconciled.Count);
        }
        result.Clear();
        result.AddRange(reconciled);
    }

    private static List<TextLayoutEngine.TextLine> BuildNativeTableLines(
        PdfUnderstandingPageContext context,
        IReadOnlyList<PdfUnderstandingLine> lines) {
        bool hasNativeLines = false;
        bool collectWordRuns = false;
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            if ((lineIndex & 255) == 0) context.ThrowIfCancellationRequested();
            if (lines[lineIndex].SourceKind == PdfLogicalContentSourceKind.Native) continue;
            collectWordRuns = true;
            break;
        }

        // Complete native input uses decoded runs, including the positioning carried by whitespace.
        // Only a mixed-source page needs to collect and deduplicate runs from the accepted words.
        List<PdfTextSpan>? sourceRuns = collectWordRuns ? new List<PdfTextSpan>() : null;
        HashSet<PdfTextSpan>? seen = collectWordRuns ? new HashSet<PdfTextSpan>() : null;
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            context.ConsumeWork();
            PdfUnderstandingLine line = lines[lineIndex];
            if (line.SourceKind != PdfLogicalContentSourceKind.Native) continue;
            hasNativeLines = true;
            if (string.IsNullOrWhiteSpace(line.Text) || !IsHorizontalBaseline(line.RotationDegrees)) continue;

            for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                IReadOnlyList<PdfTextSpan> wordRuns = line.Words[wordIndex].SourceRuns;
                if (sourceRuns is null) {
                    // Keep the inspection budget charge even though the decoded list supplies the runs.
                    if (wordRuns.Count > 0) context.ConsumeWork(wordRuns.Count);
                    continue;
                }
                for (int runIndex = 0; runIndex < wordRuns.Count; runIndex++) {
                    context.ConsumeWork();
                    PdfTextSpan sourceRun = wordRuns[runIndex];
                    if (sourceRun.IsArtifactContent) continue;
                    if (seen!.Add(sourceRun)) sourceRuns.Add(sourceRun);
                }
            }
        }

        if (!hasNativeLines) return new List<TextLayoutEngine.TextLine>();

        // Table inference needs the original positioned runs. Reconstructing table rows from
        // already-grouped understanding lines changes the baseline and gap evidence and can
        // collapse rows emitted by Office producers. Reuse the shared layout primitive over
        // the native runs owned by the accepted lines instead.
        return TextLayoutEngine.BuildLines(
            (IReadOnlyList<PdfTextSpan>?)sourceRuns ?? GetNonArtifactDecodedRuns(context),
            context.LayoutOptions.ToEngineOptions(),
            context.ConsumeWorkCallback,
            context.CancellationCheck);
    }

    private static IReadOnlyList<PdfTextSpan> GetNonArtifactDecodedRuns(PdfUnderstandingPageContext context) {
        IReadOnlyList<PdfTextSpan> runs = context.DecodedRuns;
        List<PdfTextSpan>? filtered = null;
        for (int index = 0; index < runs.Count; index++) {
            context.ConsumeWork();
            PdfTextSpan run = runs[index];
            if (run.IsArtifactContent) {
                if (filtered is not null) continue;
                filtered = new List<PdfTextSpan>(runs.Count - 1);
                for (int prior = 0; prior < index; prior++) {
                    if ((prior & 255) == 0) context.ThrowIfCancellationRequested();
                    filtered.Add(runs[prior]);
                }
            } else {
                filtered?.Add(run);
            }
        }
        return (IReadOnlyList<PdfTextSpan>?)filtered ?? runs;
    }

    private static bool IsHorizontalBaseline(double rotationDegrees) {
        double normalized = Math.Abs(PdfAdvancedUnderstandingStages.NormalizeAngle(rotationDegrees));
        return normalized <= 5D || normalized >= 175D;
    }
}
