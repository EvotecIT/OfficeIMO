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
        (double Left, double Right) margins = MarginsBeside(band);
        while (Math.Max((minimumOuterWidth ?? 0D) - style.MarginLeft - style.MarginRight,
            ResolveBoxWidth(Math.Max(1D, width - margins.Left - margins.Right), style)) > width - margins.Left - margins.Right + 0.0001D) {
            double next = context.NextBottomAfter(y);
            if (next <= y + 0.0001D) break;
            y = next;
            band = context.ResolveUsableBand(ref y, height);
            margins = MarginsBeside(band);
        }
        if (band.Left <= 0D && band.Right >= width) return style;
        HtmlRenderBoxStyle placed = style.Clone();
        placed.MarginLeft = margins.Left;
        placed.MarginRight = margins.Right;
        return placed;

        // Floats can stand in the margins of the box, which only its border box avoids.
        (double Left, double Right) MarginsBeside(InlineFloatBand room) => (
            room.Left <= 0D ? style.MarginLeft : Math.Max(style.MarginLeft, room.Left),
            room.Right >= width ? style.MarginRight : Math.Max(style.MarginRight, width - room.Right));
    }

    private sealed class InlineFloatContext {
        private readonly double _width;
        private readonly FloatPlacements _placements;
        private readonly double _originX, _originY;
        private readonly HtmlFloatExclusionHistory _inheritedFloats;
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
        /// <summary>The highest place below that start with room for text, as long as the current line is empty.</summary>
        internal double EmptyLineTop { get; set; }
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

        internal InlineFloatContext(double width, Action<long> chargeScannedFloats, HtmlFloatExclusionHistory? inheritedFloats = null)
            : this(width, new FloatPlacements(), 0D, 0D,
                inheritedFloats ?? new HtmlFloatExclusionHistory(), new List<HtmlFloatExclusion>(), chargeScannedFloats) { }

        private InlineFloatContext(double width, FloatPlacements placements, double originX, double originY, HtmlFloatExclusionHistory inheritedFloats,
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

        /// <summary>The floats that reach into or below a block whose content starts at a position in it, in its own coordinates.</summary>
        internal IReadOnlyList<InlineFloatPlacement> GetFragmentPlacements(double contentY, out bool hasFloatsAbove) {
            var fragment = new List<InlineFloatPlacement>();
            // The tolerance keeps the floats that end where the block starts.
            foreach (InlineFloatPlacement item in _placements.Below(_originY - contentY - 0.001D, _placements.Count, _chargeScannedFloats))
                fragment.Add(new InlineFloatPlacement(item.Run, item.X - _originX, item.Y - _originY + contentY, item.Width, item.Height));
            fragment.Reverse();
            hasFloatsAbove = fragment.Count < _placements.Count;
            return fragment;
        }

        /// <summary>Whether a float that meets a condition stands above and below a position in this box.</summary>
        internal bool HasFloatAcross(double y, Func<HtmlRenderFlowBlock, bool> matches) {
            foreach (InlineFloatPlacement item in _placements.Between(y + _originY, y + _originY, _chargeScannedFloats))
                if (item.Y < y + _originY - 0.0001D && item.Bottom > y + _originY + 0.0001D && matches(item.Run.FloatingBlock!)) return true;
            return false;
        }

        internal InlineFloatContext At(double width, double x, double y) =>
            new InlineFloatContext(width, _placements, _originX + x, _originY + y, _inheritedFloats, _originatingPageExclusions,
                _chargeScannedFloats);

        /// <summary>Retains preceding floats while a child layout may need to be abandoned and repeated.</summary>
        internal (int Placements, int Exclusions) CapturePlacementState() =>
            (_placements.Count, _originatingPageExclusions.Count);

        /// <summary>Moves the floats placed since a captured state along with the box that contains them.</summary>
        internal void ShiftPlacements(int first, double offset) {
            InlineFloatPlacement[] moved = _placements.CopyFrom(first);
            _placements.RemoveFrom(first);
            foreach (InlineFloatPlacement item in moved)
                _placements.Add(new InlineFloatPlacement(item.Run, item.X, item.Y + offset, item.Width, item.Height));
        }

        /// <summary>Whether a float placed before the given one reaches below a position in this box.</summary>
        internal bool HasFloatsBelow(double y, int before) =>
            Math.Max(_placements.FurthestBottom("both", before), _inheritedFloats.FurthestBottom("both")) > _originY + y + 0.0001D;

        /// <summary>Discards only the effects appended by an abandoned child layout.</summary>
        internal void RestorePlacementState((int Placements, int Exclusions) state) {
            _placements.RemoveFrom(state.Placements);
            _originatingPageExclusions.RemoveRange(state.Exclusions, _originatingPageExclusions.Count - state.Exclusions);
        }

        /// <summary>Lets a float take its room while lines are only tried out; the captured state is restored afterwards.</summary>
        internal void Reserve(InlineFloatPlacement placement) => Register(placement);

        private void Register(InlineFloatPlacement placement) => _placements.Add(
            new InlineFloatPlacement(placement.Run, placement.X + _originX, placement.Y + _originY, placement.Width, placement.Height));

        internal double Bottom => Math.Max(0D, _placements.FurthestBottom("both", _placements.Count) - _originY);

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
                return Math.Max(top, _inheritedFloats.LowestTop) - _originY;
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
            _chargeScannedFloats(_originatingPageExclusions.Count);
            double left = 0D;
            double right = _width;
            double bottom = y + Math.Max(0.01D, height);
            foreach (HtmlFloatExclusion exclusion in _inheritedFloats.Between(y + _originY, bottom + _originY, _chargeScannedFloats)
                .Concat(_originatingPageExclusions)) {
                if (exclusion.Width <= 0.01D) continue;
                if (exclusion.Y >= bottom + _originY - 0.0001D || exclusion.Bottom <= y + _originY + 0.0001D) continue;
                if (exclusion.Right <= _originX || exclusion.X >= _originX + _width) continue;
                if (exclusion.Side == "right") right = Math.Max(0D, Math.Min(right, exclusion.X - _originX));
                else left = Math.Min(_width, Math.Max(left, exclusion.Right - _originX));
            }
            foreach (InlineFloatPlacement placement in _placements.Between(y + _originY, bottom + _originY, _chargeScannedFloats)) {
                // Negative margins can leave a float without any width; it takes no room from the content.
                if (placement.Width <= 0.01D) continue;
                if (placement.Y >= bottom + _originY - 0.0001D || placement.Bottom <= y + _originY + 0.0001D) continue;
                if (placement.Right <= _originX || placement.X >= _originX + _width) continue;
                if (placement.Run.FloatSide == "right") right = Math.Max(0D, Math.Min(right, placement.X - _originX));
                else left = Math.Min(_width, Math.Max(left, placement.Right - _originX));
            }
            return new InlineFloatBand(left, Math.Max(left, right));
        }

        private double NextPlacementBottomAfter(double y) {
            double next = double.PositiveInfinity;
            foreach (InlineFloatPlacement placement in _placements.Between(y, y, _chargeScannedFloats)) next = Math.Min(next, placement.Bottom);
            // A float that starts below the nearest bottom ends below it as well.
            for (int index = _placements.CountStartingBefore(y);
                index < _placements.Count && _placements[index].Y < next; index++) {
                _chargeScannedFloats(1L);
                if (_placements[index].Bottom > y) next = Math.Min(next, _placements[index].Bottom);
            }
            return next;
        }

        internal double NextBottomAfter(double y) {
            double next = NextPlacementBottomAfter(y + _originY + 0.0001D);
            _chargeScannedFloats(_originatingPageExclusions.Count);
            foreach (HtmlFloatExclusion exclusion in _inheritedFloats.Between(y + _originY, next, _chargeScannedFloats)
                .Concat(_originatingPageExclusions)) {
                if (exclusion.Bottom > y + _originY + 0.0001D) next = Math.Min(next, exclusion.Bottom);
            }
            return double.IsPositiveInfinity(next) ? y : next - _originY;
        }

        internal double Clearance(string clearSide) => Clearance(clearSide, 0, out _);

        internal double Clearance(string clearSide, int firstLocalFloat, out double localBottom) {
            localBottom = 0D;
            if (clearSide == "none") return 0D;

            _chargeScannedFloats(_originatingPageExclusions.Count);
            double furthest = _placements.FurthestBottom(clearSide, _placements.Count);
            double bottom = Math.Max(0D, furthest - _originY);
            if (furthest > _placements.FurthestBottom(clearSide, firstLocalFloat)) {
                localBottom = bottom;
            } else {
                // An earlier float reaches as far as the local ones, which then need their own answer.
                _chargeScannedFloats(Math.Max(0, _placements.Count - firstLocalFloat));
                for (int index = firstLocalFloat; index < _placements.Count; index++) {
                    InlineFloatPlacement item = _placements[index];
                    if (clearSide == "both" || item.Run.FloatSide == clearSide) localBottom = Math.Max(localBottom, item.Bottom - _originY);
                }
            }
            bottom = Math.Max(bottom, _inheritedFloats.FurthestBottom(clearSide) - _originY);
            foreach (HtmlFloatExclusion item in _originatingPageExclusions) {
                if (clearSide == "both" || item.Side == clearSide) bottom = Math.Max(bottom, item.Bottom - _originY);
            }
            return bottom;
        }

        /// <summary>The floats of one formatting context in the order they were placed, with how far down they reach so far.</summary>
        private sealed class FloatPlacements {
            private readonly List<InlineFloatPlacement> _items = new();
            private readonly HtmlFloatReach _reach = new();
            // Every float starts at or below the one before it, unless a box with floats moved up after they were placed.
            private bool _ordered = true;

            internal int Count => _items.Count;
            internal InlineFloatPlacement this[int index] => _items[index];

            internal void Add(InlineFloatPlacement item) {
                _ordered = _items.Count == 0 || _ordered && item.Y >= _items[_items.Count - 1].Y;
                _items.Add(item);
                _reach.Add(item.Run.FloatSide, item.Y, item.Bottom);
            }

            internal InlineFloatPlacement[] CopyFrom(int index) => _items.GetRange(index, _items.Count - index).ToArray();

            internal void RemoveFrom(int index) {
                _items.RemoveRange(index, _items.Count - index);
                _reach.RemoveFrom(index);
            }

            /// <summary>The number of leading floats that hold all floats starting above a position.</summary>
            internal int CountStartingBefore(double y) {
                if (!_ordered) return _items.Count;
                int low = 0;
                int high = _items.Count;
                while (low < high) {
                    int middle = low + ((high - low) >> 1);
                    if (_items[middle].Y < y) low = middle + 1;
                    else high = middle;
                }
                return low;
            }

            /// <summary>The floats that start above an end and reach below a start, without those far above and below them.</summary>
            internal IEnumerable<InlineFloatPlacement> Between(double start, double end, Action<long> charge) =>
                Below(start, CountStartingBefore(end), charge);

            internal IEnumerable<InlineFloatPlacement> Below(double position, int count, Action<long> charge) {
                foreach (int index in _reach.Below(position, count, charge)) yield return _items[index];
            }

            internal double FurthestBottom(string side, int count) => _reach.FurthestBottom(side, count);
        }
    }

}
