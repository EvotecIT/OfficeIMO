namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private static bool EstablishesIndependentFloatContext(HtmlRenderBoxStyle style) =>
        style.Display == "flow-root" || style.Display == "inline-block"
        || style.Display == "flex" || style.Display == "grid" || style.Display == "table"
        || (style.OverflowX != "visible" && style.OverflowX != "clip")
        || (style.OverflowY != "visible" && style.OverflowY != "clip")
        || IsVerticalWritingMode(style.WritingMode);

    /// <summary>Tells whether a block only carries floats, which leaves the normal flow where it was.</summary>
    private static bool IsFloatOnlyBlock(HtmlRenderFlowBlock block) =>
        block.OwnerElement == null && block.NormalFlowAdvance <= 0.0001D && block.PagedPaintExtent > 0.0001D
        && !block.HasZeroHeightOrdinaryContent && !block.RetainsZeroHeightFlowCarrier;

    private static HtmlRenderFlowBlock CreateFloatClearanceBlock(double width, double height) =>
        new HtmlRenderFlowBlock(width, height, Array.Empty<HtmlRenderVisual>(),
            HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, false, "float-clearance");

    private HtmlRenderBoxStyle PlaceIndependentBlockBesideFloats(HtmlRenderBoxStyle style, double width,
        InlineFloatContext context, ref double y, double? minimumOuterWidth = null) {
        if (!context.HasFloats || !EstablishesIndependentFloatContext(style)) return style;
        double height = Math.Max(ResolveTextLineMetrics(string.Empty, style).Height, style.ExplicitHeight ?? 0D);
        InlineFloatBand band = context.ResolveUsableBand(ref y, height);
        while (Math.Max(minimumOuterWidth ?? 0D,
            ResolveBoxWidth(Math.Max(1D, band.Width - style.MarginLeft - style.MarginRight), style)
                + style.MarginLeft + style.MarginRight) > band.Width + 0.0001D) {
            double next = context.NextBottomAfter(y);
            if (next <= y + 0.0001D) break;
            y = next;
            band = context.ResolveUsableBand(ref y, height);
        }
        if (band.Left <= 0D && band.Right >= width) return style;
        HtmlRenderBoxStyle placed = style.Clone();
        placed.MarginLeft += band.Left;
        placed.MarginRight += width - band.Right;
        return placed;
    }

    private sealed class InlineFloatContext {
        private readonly double _width;
        private readonly List<InlineFloatPlacement> _placements;
        private readonly double _originX, _originY;
        private readonly IReadOnlyList<HtmlFloatExclusion> _inheritedFloats;
        private readonly List<HtmlFloatExclusion> _originatingPageExclusions;
        private readonly Action<long> _chargeScannedFloats;
        internal IReadOnlyList<HtmlFloatExclusion> OriginatingPageExclusions => _originatingPageExclusions
            .Select(item => item.Shift(-_originX, -_originY)).ToArray();

        internal void ReserveOriginatingPageExclusion(InlineFloatPlacement placement, double start, double end) {
            if (end <= start + 0.0001D) return;
            _originatingPageExclusions.Add(new HtmlFloatExclusion(
                placement.X + _originX, start + _originY, placement.Width, end - start, placement.Run.FloatSide));
        }

        internal double FirstLineIndent;
        private List<InlineFloatPlacement>? _linePlacements;
        private List<HtmlInlineRun>? _waitingFloats;
        internal PagedFloatBoundary? PageBoundary { get; private set; }
        /// <summary>Where the current line was requested, before earlier floats moved it down.</summary>
        internal double LineStart { get; set; }
        internal bool HasWaitingFloats => _waitingFloats?.Count > 0;

        /// <summary>Collects the floats of one run of lines in the given list.</summary>
        internal void BeginLines(List<InlineFloatPlacement> placements, PagedFloatBoundary? pageBoundary) {
            _linePlacements = placements;
            _waitingFloats = null;
            PageBoundary = pageBoundary;
        }

        internal void WaitForLineEnd(HtmlInlineRun run) => (_waitingFloats ??= new List<HtmlInlineRun>()).Add(run);

        internal IReadOnlyList<HtmlInlineRun> TakeWaitingFloats() {
            IReadOnlyList<HtmlInlineRun>? waiting = _waitingFloats;
            _waitingFloats = null;
            return waiting ?? Array.Empty<HtmlInlineRun>();
        }

        internal bool IndentAtRight;

        internal InlineFloatContext(double width, Action<long> chargeScannedFloats, IReadOnlyList<HtmlFloatExclusion>? inheritedFloats = null)
            : this(width, new List<InlineFloatPlacement>(), 0D, 0D,
                inheritedFloats ?? Array.Empty<HtmlFloatExclusion>(), new List<HtmlFloatExclusion>(), chargeScannedFloats) { }

        private InlineFloatContext(double width, List<InlineFloatPlacement> placements, double originX, double originY, IReadOnlyList<HtmlFloatExclusion> inheritedFloats,
            List<HtmlFloatExclusion> originatingPageExclusions, Action<long> chargeScannedFloats) {
            _width = Math.Max(1D, width);
            _placements = placements;
            _originX = originX;
            _originY = originY;
            _inheritedFloats = inheritedFloats;
            _originatingPageExclusions = originatingPageExclusions;
            _chargeScannedFloats = chargeScannedFloats;
        }

        internal bool HasFloats => _placements.Count > 0 || _inheritedFloats.Count > 0 || _originatingPageExclusions.Count > 0;
        internal IReadOnlyList<InlineFloatPlacement> GetFragmentPlacements(double contentY) => _placements
            .Select(item => new InlineFloatPlacement(item.Run, item.X - _originX,
                item.Y - _originY + contentY, item.Width, item.Height)).ToArray();
        internal InlineFloatContext At(double width, double x, double y) =>
            new InlineFloatContext(width, _placements, _originX + x, _originY + y, _inheritedFloats, _originatingPageExclusions,
                _chargeScannedFloats);

        /// <summary>Retains preceding floats while a child layout may need to be abandoned and repeated.</summary>
        internal (int Placements, int Exclusions) CapturePlacementState() =>
            (_placements.Count, _originatingPageExclusions.Count);

        /// <summary>Moves the floats placed since a captured state along with the box that contains them.</summary>
        internal void ShiftPlacements(int first, double offset) {
            for (int index = first; index < _placements.Count; index++) {
                InlineFloatPlacement item = _placements[index];
                _placements[index] = new InlineFloatPlacement(item.Run, item.X, item.Y + offset, item.Width, item.Height);
            }
        }

        /// <summary>Whether moving the floats placed since a captured state would lift one above an earlier float.</summary>
        internal bool ShiftBreaksFloatOrder(int first, double offset) {
            if (offset >= -0.0001D || first >= _placements.Count) return false;
            double earlier = first > 0 ? _placements[first - 1].Y : double.NegativeInfinity;
            foreach (HtmlFloatExclusion exclusion in _inheritedFloats) earlier = Math.Max(earlier, exclusion.Y);
            return _placements[first].Y + offset < earlier - 0.0001D;
        }

        /// <summary>Whether a float placed before the given one reaches below a position in this box.</summary>
        internal bool HasFloatsBelow(double y, int before) {
            _chargeScannedFloats((long)before + _inheritedFloats.Count);
            for (int index = 0; index < before; index++) if (_placements[index].Bottom > _originY + y + 0.0001D) return true;
            return _inheritedFloats.Any(item => item.Bottom > _originY + y + 0.0001D);
        }

        /// <summary>Discards only the effects appended by an abandoned child layout.</summary>
        internal void RestorePlacementState((int Placements, int Exclusions) state) {
            _placements.RemoveRange(state.Placements, _placements.Count - state.Placements);
            _originatingPageExclusions.RemoveRange(state.Exclusions, _originatingPageExclusions.Count - state.Exclusions);
        }

        private void Register(InlineFloatPlacement placement) => _placements.Add(
            new InlineFloatPlacement(placement.Run, placement.X + _originX, placement.Y + _originY, placement.Width, placement.Height));

        internal double Bottom {
            get {
                _chargeScannedFloats(_placements.Count);
                return _placements.Count == 0 ? 0D : Math.Max(0D, _placements.Max(item => item.Bottom) - _originY);
            }
        }

        internal static double OuterWidth(HtmlInlineRun run) => run.FloatOuterWidth ?? Math.Max(0.01D, run.FloatingBlock!.Width);

        internal InlineFloatPlacement Place(HtmlInlineRun run, double requestedY) {
            InlineFloatPlacement placement = Locate(run, requestedY);
            Register(placement);
            _linePlacements?.Add(placement);
            return placement;
        }

        /// <summary>
        /// Finds the highest place for a float: not above an earlier float, below the floats it clears,
        /// and where its margin box fits beside the floats that are already there.
        /// </summary>
        internal InlineFloatPlacement Locate(HtmlInlineRun run, double requestedY) {
            double outerWidth = OuterWidth(run);
            double height = Math.Max(0.01D, run.FloatingBlock!.Height);
            double y = Math.Max(Math.Max(requestedY, Clearance(run.ClearSide)), LastFloatTop);
            InlineFloatBand band = ResolveBand(y, height);
            while (outerWidth > band.Width + 0.0001D) {
                double next = NextBottomAfter(y);
                if (next <= y + 0.0001D) break;
                y = next;
                band = ResolveBand(y, height);
            }
            double x = run.FloatSide == "right" ? band.Right - outerWidth : band.Left;
            return new InlineFloatPlacement(run, x, y, Math.Max(0.01D, outerWidth), height);
        }

        // Every float starts at or below the one before it, so the newest one is the lowest.
        private double LastFloatTop {
            get {
                double top = _placements.Count > 0 ? _placements[_placements.Count - 1].Y : double.NegativeInfinity;
                foreach (HtmlFloatExclusion exclusion in _inheritedFloats) top = Math.Max(top, exclusion.Y);
                return top - _originY;
            }
        }

        internal InlineFloatBand ResolveUsableBand(ref double y, double height) {
            InlineFloatBand band = ResolveBand(y, height);
            while (band.Width <= 0.01D) {
                double next = NextBottomAfter(y);
                if (next <= y + 0.0001D) break;
                y = next;
                band = ResolveBand(y, height);
            }
            return band;
        }

        internal InlineFloatBand ResolveBand(double y, double height) {
            _chargeScannedFloats((long)_placements.Count + _inheritedFloats.Count + _originatingPageExclusions.Count);
            double left = 0D;
            double right = _width;
            double bottom = y + Math.Max(0.01D, height);
            foreach (HtmlFloatExclusion exclusion in _inheritedFloats.Concat(_originatingPageExclusions)) {
                if (exclusion.Width <= 0.01D) continue;
                if (exclusion.Y >= bottom + _originY - 0.0001D || exclusion.Bottom <= y + _originY + 0.0001D) continue;
                if (exclusion.Right <= _originX || exclusion.X >= _originX + _width) continue;
                if (exclusion.Side == "right") right = Math.Max(0D, Math.Min(right, exclusion.X - _originX));
                else left = Math.Min(_width, Math.Max(left, exclusion.Right - _originX));
            }
            foreach (InlineFloatPlacement placement in _placements) {
                // Negative margins can leave a float without any width; it takes no room from the content.
                if (placement.Width <= 0.01D) continue;
                if (placement.Y >= bottom + _originY - 0.0001D || placement.Bottom <= y + _originY + 0.0001D) continue;
                if (placement.Right <= _originX || placement.X >= _originX + _width) continue;
                if (placement.Run.FloatSide == "right") right = Math.Max(0D, Math.Min(right, placement.X - _originX));
                else left = Math.Min(_width, Math.Max(left, placement.Right - _originX));
            }
            return new InlineFloatBand(left, Math.Max(left, right));
        }

        internal double NextBottomAfter(double y) {
            _chargeScannedFloats((long)_placements.Count + _inheritedFloats.Count + _originatingPageExclusions.Count);
            return _placements.Select(item => item.Bottom)
            .Concat(_inheritedFloats.Select(item => item.Bottom))
            .Concat(_originatingPageExclusions.Select(item => item.Bottom))
            .Where(bottom => bottom > y + _originY + 0.0001D)
            .Select(bottom => bottom - _originY)
            .DefaultIfEmpty(y)
            .Min();
        }

        internal double Clearance(string clearSide) => Clearance(clearSide, 0, out _);

        internal double Clearance(string clearSide, int firstLocalFloat, out double localBottom) {
            localBottom = 0D;
            if (clearSide == "none") return 0D;

            _chargeScannedFloats(_placements.Count + _inheritedFloats.Count + _originatingPageExclusions.Count);
            double bottom = 0D;
            for (int i = 0; i < _placements.Count; i++) {
                InlineFloatPlacement item = _placements[i];
                if (clearSide != "both" && item.Run.FloatSide != clearSide) continue;
                bottom = Math.Max(bottom, item.Bottom - _originY);
                if (i >= firstLocalFloat) localBottom = Math.Max(localBottom, item.Bottom - _originY);
            }
            foreach (HtmlFloatExclusion item in _inheritedFloats.Concat(_originatingPageExclusions)) {
                if (clearSide == "both" || item.Side == clearSide) bottom = Math.Max(bottom, item.Bottom - _originY);
            }
            return bottom;
        }
    }

}
