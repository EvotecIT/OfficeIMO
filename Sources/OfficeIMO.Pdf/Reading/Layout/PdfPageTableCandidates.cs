namespace OfficeIMO.Pdf;

/// <summary>
/// One page's table evidence, read by every table heuristic on the page: the native text lines, the painted
/// rulings, and the views of them that grid recovery derives (merged and joined rulings, their row groups, and
/// the distinct runs grids assign to cells). Each view is built on first use and kept for the page's detection.
/// A heuristic that reads a kept view charges the work its construction charged, so the page budget is spent as
/// if every heuristic had built the view itself.
/// </summary>
internal sealed class PdfPageTableCandidates {
    private List<PdfTableFill>? _fills;
    private List<PdfTableRuling>? _mergedHorizontal;
    private List<PdfTableRuling>? _mergedVertical;
    private long _mergedWork;
    private List<PdfTableRuling>? _joined;
    private List<List<PdfTableRuling>>? _joinedRows;
    private long _joinedWork;
    private PdfTextSpan[]? _gridSpans;
    private long _gridSpanWork;
    private List<PdfTextSpan>? _latticeSpans;
    private long _latticeSpanWork;
    private List<PdfTableRuling>? _latticeHorizontal;
    private List<PdfTableRuling>? _latticeVertical;
    private long _latticeRuleWork;
    private List<TableDetector.RegionLine>? _regionLines;
    private long _regionLineWork;

    internal PdfPageTableCandidates(PdfUnderstandingPageContext context, List<TextLayoutEngine.TextLine> lines,
        IReadOnlyList<PdfTableRuling> rulings, IReadOnlyList<PdfTableRuling> latticeRulings, bool canRefineExistingGeometry) {
        Context = context;
        Lines = lines;
        Rulings = rulings;
        LatticeRulings = latticeRulings;
        CanRefineExistingGeometry = canRefineExistingGeometry;
    }

    internal PdfUnderstandingPageContext Context { get; }

    /// <summary>The page's native text lines, in reading order.</summary>
    internal List<TextLayoutEngine.TextLine> Lines { get; }

    /// <summary>Fully visible straight strokes of the strict ruling profile.</summary>
    internal IReadOnlyList<PdfTableRuling> Rulings { get; }

    /// <summary>Painted borders the lattice recovery reads.</summary>
    internal IReadOnlyList<PdfTableRuling> LatticeRulings { get; }

    /// <summary>True when the strict rulings may refine the geometry of a table found in the text.</summary>
    internal bool CanRefineExistingGeometry { get; }

    /// <summary>The strict rulings of each orientation with the segments of each straight rule merged.</summary>
    internal (List<PdfTableRuling> Horizontal, List<PdfTableRuling> Vertical) GetMergedRulings() {
        if (_mergedHorizontal is null) {
            long before = Context.WorkUnitsConsumed;
            _mergedHorizontal = TableDetector.MergeRulingSegments(Rulings, true, Context);
            _mergedVertical = TableDetector.MergeRulingSegments(Rulings, false, Context);
            _mergedWork = Context.WorkUnitsConsumed - before;
        } else {
            ChargeAgain(_mergedWork);
        }
        return (_mergedHorizontal, _mergedVertical!);
    }

    /// <summary>
    /// The strict rulings with collinear segments joined, and the joined horizontal rules grouped by equal extent,
    /// in the order closed-grid refinement reads them.
    /// </summary>
    internal (List<PdfTableRuling> Joined, List<List<PdfTableRuling>> HorizontalGroups) GetJoinedRulings() {
        if (_joined is null) {
            long before = Context.WorkUnitsConsumed;
            _joined = TableDetector.JoinCollinearRulings(Rulings, Context);
            _joinedRows = TableDetector.GroupRulingsByExtent(_joined, Context);
            _joinedWork = Context.WorkUnitsConsumed - before;
        } else {
            ChargeAgain(_joinedWork);
        }
        return (_joined, _joinedRows!);
    }

    /// <summary>
    /// The distinct runs with visible text and no artifact marking, in line order, that closed grids assign to
    /// their cells. Reading them charges one unit per run of every line.
    /// </summary>
    internal PdfTextSpan[] GetGridSpans() {
        if (_gridSpans is null) {
            var seen = new HashSet<PdfTextSpan>();
            var spans = new List<PdfTextSpan>();
            long count = 0;
            foreach (TextLayoutEngine.TextLine line in Lines) {
                count += line.Spans.Count;
                foreach (PdfTextSpan span in line.Spans) {
                    if (!seen.Add(span) || span.IsArtifactContent || string.IsNullOrWhiteSpace(span.Text)) continue;
                    spans.Add(span);
                }
            }
            _gridSpans = spans.ToArray();
            _gridSpanWork = count;
        }
        ChargeAgain(_gridSpanWork);
        return _gridSpans;
    }

    /// <summary>The distinct visible runs lattice recovery assigns to cells.</summary>
    internal List<PdfTextSpan> GetLatticeSpans() {
        if (_latticeSpans is null) {
            long before = Context.WorkUnitsConsumed;
            _latticeSpans = TableDetector.CollectLatticeSpans(Lines, Context);
            _latticeSpanWork = Context.WorkUnitsConsumed - before;
        } else {
            ChargeAgain(_latticeSpanWork);
        }
        return _latticeSpans;
    }

    /// <summary>The lattice borders of each orientation with the pieces of each rule joined.</summary>
    internal (List<PdfTableRuling> Horizontal, List<PdfTableRuling> Vertical) GetLatticeRules() {
        if (_latticeHorizontal is null) {
            long before = Context.WorkUnitsConsumed;
            // Kept together, so running out of the budget between them leaves neither.
            List<PdfTableRuling> horizontal = TableDetector.MergeLatticeRules(LatticeRulings, true, Context);
            _latticeVertical = TableDetector.MergeLatticeRules(LatticeRulings, false, Context);
            _latticeHorizontal = horizontal;
            _latticeRuleWork = Context.WorkUnitsConsumed - before;
        } else {
            ChargeAgain(_latticeRuleWork);
        }
        return (_latticeHorizontal, _latticeVertical!);
    }

    /// <summary>The lines cut into words, from the top of the page down, that tables found by their text and by a few rules read.</summary>
    internal List<TableDetector.RegionLine> GetRegionLines() {
        if (_regionLines is null) {
            long before = Context.WorkUnitsConsumed;
            _regionLines = TableDetector.ReadRegionLines(Lines, Context);
            _regionLineWork = Context.WorkUnitsConsumed - before;
        } else {
            ChargeAgain(_regionLineWork);
        }
        return _regionLines;
    }

    /// <summary>The coloured areas the page paints, in the order it paints them and the space its text is read in.</summary>
    internal List<PdfTableFill> GetFills() {
        if (_fills is not null) return _fills;
        _fills = new List<PdfTableFill>();
        if (Context.Page.GetCollectedTablePaint() is not { Fills.Count: > 0 } paint) return _fills;
        var (box, rotation, userUnit) = Context.Page.GetVisualMapping();
        (_, double height) = PdfVisualCoordinateMapper.GetVisualSize(box, rotation, userUnit);
        Matrix2D inverse = PdfVisualCoordinateMapper.InvertVisualTransform(PdfVisualCoordinateMapper.CreateTransform(box, rotation, userUnit));
        Context.ConsumeWork(paint.Fills.Count);
        foreach (PdfLogicalTableCellStyleAnalysis.FillRectangle fill in paint.Fills) {
            (double X, double Y) first = Map(fill.Left, fill.Top), second = Map(fill.Right, fill.Bottom);
            _fills.Add(new PdfTableFill(Math.Min(first.X, second.X), Math.Min(first.Y, second.Y), Math.Max(first.X, second.X), Math.Max(first.Y, second.Y), fill.Color, fill.PaintOrder, fill.HidesBelow));
        }
        PdfStableSort.Sort(_fills, static (one, other) => one.PaintOrder.CompareTo(other.PaintOrder));
        return _fills;

        (double X, double Y) Map(double x, double y) {
            (double X, double Y) user = inverse.Transform(x, height - y);
            return Context.ReadingFrame is null ? user : Context.ReadingFrame.ToFrame(user.X, user.Y);
        }
    }

    /// <summary>The coloured areas that show at a height of the page. What later areas cover there from end to end is left out.</summary>
    internal List<PdfTableFill> GetVisibleFills(double y) {
        List<PdfTableFill> fills = GetFills();
        var visible = new List<PdfTableFill>();
        if (fills.Count == 0) return visible;
        Context.ConsumeWork(fills.Count);
        var hidden = new List<(double From, double To)>();
        for (int index = fills.Count - 1; index >= 0; index--) {
            PdfTableFill fill = fills[index];
            if (fill.Bottom >= y || fill.Top <= y) continue;
            Context.ConsumeWork(hidden.Count + 1L);
            if (hidden.Exists(range => range.From <= fill.Left + 0.5D && range.To >= fill.Right - 0.5D)) continue;
            visible.Add(fill);
            if (!fill.HidesBelow) continue;
            (double from, double to) = (fill.Left, fill.Right);
            for (int other = hidden.Count - 1; other >= 0; other--) {
                if (hidden[other].From > to || hidden[other].To < from) continue;
                from = Math.Min(from, hidden[other].From);
                to = Math.Max(to, hidden[other].To);
                hidden.RemoveAt(other);
            }
            hidden.Add((from, to));
        }
        visible.Reverse();
        return visible;
    }

    private void ChargeAgain(long work) {
        if (work > 0) Context.ConsumeWork(work);
    }
}

/// <summary>A coloured area of the page, from its lower left to its upper right corner.</summary>
internal readonly record struct PdfTableFill(double Left, double Bottom, double Right, double Top, OfficeColor Color, double PaintOrder, bool HidesBelow);
