namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// The area text keeps clear of, in page points. A polygon wrap also carries its exclusion and the
    /// picture frame, offset from Left and Top, so moving Top and Bottom moves the polygon with them.
    /// </summary>
    private readonly record struct TextExclusionBounds(double Left, double Right, double Top,
        double Bottom, PdfImageTextWrapKind Kind, PdfImageTextExclusion? Wrap = null,
        double PictureLeftOffset = 0D, double PictureTopOffset = 0D, double PictureWidth = 0D, double PictureHeight = 0D,
        PdfImageTextWrapSide Side = PdfImageTextWrapSide.BothSides);

    /// <summary>
    /// The horizontal extent of a wrap polygon over a band of rows, widened by the wrap distances as
    /// Word does: the band grows by the top and bottom distances, the extent by the side distances.
    /// </summary>
    private static (double Left, double Right)? GetPolygonTextExclusion(TextExclusionBounds region,
        double bandBottom, double bandTop) {
        PdfImageTextExclusion wrap = region.Wrap!;
        IReadOnlyList<(double X, double Y)> polygon = wrap.Polygon!;
        double low = bandBottom - wrap.DistanceTop, high = bandTop + wrap.DistanceBottom;
        double originX = region.Left + region.PictureLeftOffset, originY = region.Top - region.PictureTopOffset;
        double left = double.PositiveInfinity, right = double.NegativeInfinity;
        for (int index = 0; index < polygon.Count; index++) {
            (double ax, double ay) = Point(polygon[index]);
            (double bx, double by) = Point(polygon[(index + 1) % polygon.Count]);
            if (Math.Max(ay, by) < low || Math.Min(ay, by) > high) continue;
            if (ay == by) {
                Include(ax); Include(bx);
                continue;
            }
            // Clip the edge to the band and keep the x range of what remains.
            double y0 = Math.Max(low, Math.Min(ay, by)), y1 = Math.Min(high, Math.Max(ay, by));
            Include(ax + (bx - ax) * (y0 - ay) / (by - ay));
            Include(ax + (bx - ax) * (y1 - ay) / (by - ay));
        }
        if (left > right) return null;
        return (left - wrap.DistanceLeft, right + wrap.DistanceRight);

        (double X, double Y) Point((double X, double Y) point) =>
            (originX + point.X * region.PictureWidth, originY - point.Y * region.PictureHeight);
        void Include(double x) { left = Math.Min(left, x); right = Math.Max(right, x); }
    }

    /// <summary>
    /// The parts of a row that a wrap polygon takes. Through wrapping lets text into the gaps between them, such as the notch of
    /// a U; otherwise, and where text keeps to one side of the picture, they count as one part.
    /// </summary>
    private static List<(double Left, double Right)> GetPolygonTextExclusions(TextExclusionBounds region, double bandBottom, double bandTop) {
        var parts = new List<(double Left, double Right)>();
        if (GetPolygonTextExclusion(region, bandBottom, bandTop) is not { } whole) return parts;
        if (region.Kind != PdfImageTextWrapKind.Through || region.Side != PdfImageTextWrapSide.BothSides) {
            parts.Add(whole);
            return parts;
        }
        PdfImageTextExclusion wrap = region.Wrap!;
        double low = bandBottom - wrap.DistanceTop, high = bandTop + wrap.DistanceBottom;
        double originX = region.Left + region.PictureLeftOffset, originY = region.Top - region.PictureTopOffset;
        (double X, double Y)[] points = wrap.Polygon!.Select(point => (originX + point.X * region.PictureWidth, originY - point.Y * region.PictureHeight)).ToArray();
        // The outline inside the band and the inside of the picture along the band's two edges cover everything between them.
        var lowCrossings = new List<double>();
        var highCrossings = new List<double>();
        for (int index = 0; index < points.Length; index++) {
            (double ax, double ay) = points[index];
            (double bx, double by) = points[(index + 1) % points.Length];
            double At(double y) => ax + (bx - ax) * (y - ay) / (by - ay);
            if (ay > low != by > low) lowCrossings.Add(At(low));
            if (ay > high != by > high) highCrossings.Add(At(high));
            if (Math.Max(ay, by) < low || Math.Min(ay, by) > high) continue;
            double first = ay == by ? ax : At(Math.Max(low, Math.Min(ay, by))), last = ay == by ? bx : At(Math.Min(high, Math.Max(ay, by)));
            parts.Add((Math.Min(first, last), Math.Max(first, last)));
        }
        foreach (List<double> crossings in new[] { lowCrossings, highCrossings }) {
            crossings.Sort();
            for (int index = 0; index + 1 < crossings.Count; index += 2) parts.Add((crossings[index], crossings[index + 1]));
        }
        parts.Sort();
        var joined = new List<(double Left, double Right)>();
        foreach ((double left, double right) in parts) {
            double start = left - wrap.DistanceLeft, end = right + wrap.DistanceRight;
            if (joined.Count > 0 && start <= joined[joined.Count - 1].Right) joined[joined.Count - 1] = (joined[joined.Count - 1].Left, Math.Max(joined[joined.Count - 1].Right, end));
            else joined.Add((start, end));
        }
        return joined;
    }

    /// <summary>Subtracts one exclusion without selecting or fitting a text interval.</summary>
    private static List<RichTextInterval> SubtractTextExclusion(IReadOnlyList<RichTextInterval> intervals,
        double left, double right) {
        var remaining = new List<RichTextInterval>();
        foreach (RichTextInterval interval in intervals) {
            double end = interval.X + interval.Width;
            if (right <= interval.X || left >= end) { remaining.Add(interval); continue; }
            if (left > interval.X) remaining.Add(new RichTextInterval(interval.X, Math.Min(end, left) - interval.X));
            if (right < end) remaining.Add(new RichTextInterval(Math.Max(interval.X, right), end - Math.Max(interval.X, right)));
        }
        return remaining;
    }

    private sealed partial class LayoutContext {
        private IEnumerable<TextExclusionBounds> GetCurrentTextExclusions() {
            foreach (var table in floatingTables)
                if (ReferenceEquals(table.Page, currentPage))
                    yield return new TextExclusionBounds(table.Left, table.Right, table.Top, table.Bottom, PdfImageTextWrapKind.Square);
            foreach (TextExclusionBounds picture in GetCurrentPictureTextExclusions()) yield return picture;
        }

        /// <summary>Lowers the flow position to where an empty line of this height stands clear of floating tables and wrapped pictures.</summary>
        private void ClearEmptyLineOfExclusions(double height, double frameX, double frameWidth) {
            if (height <= 0D || !HasTextExclusions) return;
            y -= ResolveFlowRowFrame(frameX, frameWidth, y, height,
                Math.Min(MinimumTextGapWidth, frameWidth), GetCurrentTextExclusions().ToArray()).Gap;
        }

        /// <summary>
        /// Resolves a row of the current frame. The next page can hold the same header or footer picture, so when it leaves
        /// no room for the first row of a frame, that row stands at the end of the frame over the picture, as in Word.
        /// </summary>
        private RichTextRowFrame ResolveFlowRowFrame(double left, double width, double top, double height, double minimumWidth,
            IReadOnlyList<TextExclusionBounds> exclusions, (double X, double Width)? column = null, double indent = 0D) {
            // A row that no word sizes measures the room beside a picture across its column.
            RichTextRowFrame Resolve(IReadOnlyList<TextExclusionBounds> around) => minimumWidth <= 0D && column is { } bounds
                ? ResolveColumnRowFrame(left, width, bounds, top, height, around)
                : ResolveTextRowFrame(left, width, top, height, minimumWidth, around, indent, currentOpts.UsesWord2010PictureLayout);
            RichTextRowFrame row = Resolve(exclusions);
            double lastGap = Math.Max(0D, top - height - FootnoteBodyBottom - GetClosingContainerPadding());
            if (row.Gap <= lastGap + .001D || top < GetCurrentFramePageStartY() - .001D) return row;
            TextExclusionBounds[] running = CurrentPictureExclusions().Where(picture => !IsOwnStory(picture)).Select(GetPictureTextExclusion).ToArray();
            return running.Length == 0 || Resolve(running).Gap <= lastGap + .001D
                ? row : new RichTextRowFrame(new[] { new RichTextInterval(left, width) }, lastGap);
        }

        private IEnumerable<TextExclusionBounds> GetCurrentPictureTextExclusions() =>
            CurrentPictureExclusions().Select(GetPictureTextExclusion).Where(StandsOverTextColumn);

        /// <summary>A picture with text above and below it clears the whole width of the columns it stands over, and no other column.</summary>
        private bool StandsOverTextColumn(TextExclusionBounds region) {
            if (region.Kind != PdfImageTextWrapKind.TopAndBottom || activeColumnFlow == null && columnBalanceMeasurementScope == null) return true;
            (double left, double width) = GetTextColumn();
            return region.Right > left + .001D && region.Left < left + width - .001D;
        }

        private static TextExclusionBounds GetPictureTextExclusion(PictureAnchorPlacement picture) {
            PdfImageTextExclusion wrap = picture.Exclusion!;
            if (wrap.Polygon is not { } polygon)
                return new TextExclusionBounds(picture.X - wrap.DistanceLeft,
                    picture.X + picture.Width + wrap.DistanceRight, picture.Top + wrap.DistanceTop,
                    picture.Top - picture.Height - wrap.DistanceBottom, wrap.Kind, Side: wrap.Side);
            // The bounds hold the whole polygon widened by the wrap distances; rows test the polygon itself.
            double minX = picture.X + polygon.Min(point => point.X) * picture.Width;
            double maxX = picture.X + polygon.Max(point => point.X) * picture.Width;
            double maxY = picture.Top - polygon.Min(point => point.Y) * picture.Height;
            double minY = picture.Top - polygon.Max(point => point.Y) * picture.Height;
            double left = minX - wrap.DistanceLeft, top = maxY + wrap.DistanceTop;
            return new TextExclusionBounds(left, maxX + wrap.DistanceRight, top,
                minY - wrap.DistanceBottom, wrap.Kind, wrap, picture.X - left, top - picture.Top,
                picture.Width, picture.Height, wrap.Side);
        }

        /// <summary>
        /// Returns all positive intervals for the occupied row box. A source word that fits the
        /// unobstructed frame may clear to an actual exclusion boundary; no font-based width floor applies.
        /// An indent takes its room from the first interval that holds more than the indent.
        /// With <paramref name="breaksWords"/>, the only room beside rectangles takes a word that is wider than it, as in
        /// Word 2010 and earlier layout, which breaks the word there.
        /// </summary>
        private static RichTextRowFrame ResolveTextRowFrame(double left, double width, double top,
            double height, double minimumWidth, IReadOnlyList<TextExclusionBounds> exclusions, double indent = 0D, bool breaksWords = false) {
            double originalTop = top, floor = top;
            foreach (TextExclusionBounds region in exclusions) floor = Math.Min(floor, region.Bottom);
            // Each step passes an exclusion, or a line's height beside a wrap polygon.
            double step = Math.Max(height, MinimumPolygonRowStep);
            int attempts = exclusions.Count + 2 + (int)Math.Min(MaximumPolygonRowSteps, Math.Ceiling((top - floor) / step));
            for (int attempt = 0; attempt < attempts; attempt++) {
                if (TryFitTextRow(left, width, top, height, minimumWidth, indent, exclusions, breaksWords,
                    out double nextBoundary, out bool movesByLine) is { } intervals)
                    return new RichTextRowFrame(intervals, originalTop - top);
                if (double.IsNegativeInfinity(nextBoundary) || nextBoundary >= top)
                    throw new InvalidOperationException("Picture exclusion clearance could not advance.");
                // Word moves a line down by its own height until it fits beside a wrap polygon, and up to Word 2010 layout also
                // where a rectangle leaves two rooms. Otherwise it passes a rectangle at once.
                top = movesByLine ? top - step : nextBoundary;
            }
            throw new InvalidOperationException("Picture exclusion clearance did not resolve at a finite source boundary.");
        }

        /// <summary>
        /// Measures the first line's indent from the start of the room beside an exclusion, as it is from the margin.
        /// Room that the indent fills holds no text, so the line starts in the next one. A negative one lets the line
        /// start inside the exclusion.
        /// </summary>
        private static RichTextRowFrame IndentFirstRow(RichTextRowFrame row, double indent) {
            if (indent == 0D) return row;
            RichTextInterval[] intervals = row.Intervals.SkipWhile(room => room.Width - indent <= RichTextWidthTolerance).ToArray();
            if (intervals.Length == 0) return row;
            RichTextInterval first = intervals[0];
            intervals[0] = new RichTextInterval(first.X + indent, first.Width - indent);
            return new RichTextRowFrame(intervals, row.Gap, row.StartsPage);
        }

        /// <summary>
        /// Moves a row that follows a clearing line break below every floating object beside it, or only those
        /// nearer the side it clears.
        /// </summary>
        private static double ClearTextRowOfFloats(double left, double width, double top, double height,
            PdfFloatClearance clearance, IReadOnlyList<TextExclusionBounds> exclusions) {
            for (int attempt = 0; attempt < exclusions.Count; attempt++) {
                double cleared = top;
                foreach (TextExclusionBounds region in exclusions) {
                    if (top - height >= region.Top || top <= region.Bottom || region.Right <= left || region.Left >= left + width) continue;
                    bool nearerLeft = region.Left - left <= left + width - region.Right;
                    if (clearance == PdfFloatClearance.Left && !nearerLeft || clearance == PdfFloatClearance.Right && nearerLeft) continue;
                    cleared = Math.Min(cleared, region.Bottom);
                }
                if (cleared == top) break;
                top = cleared;
            }
            return top;
        }

        /// <summary>Bounds the search beside a wrap polygon for rows of next to no height.</summary>
        private const double MinimumPolygonRowStep = .5D;
        private const int MaximumPolygonRowSteps = 100_000;

        /// <summary>The narrowest room beside a drawing that Word sets text or an empty line in, at any font size: a quarter of an inch.</summary>
        private const double MinimumTextGapWidth = 18D;

        /// <summary>
        /// Returns the row's free intervals when one fits, else null with the next row top worth trying:
        /// the bottom of a rectangular exclusion, or the next point where a wrap polygon's extent changes.
        /// </summary>
        private static List<RichTextInterval>? TryFitTextRow(double left, double width, double top, double height,
            double minimumWidth, double indent, IReadOnlyList<TextExclusionBounds> exclusions, bool breaksWords, out double nextBoundary, out bool movesByLine) {
            var intervals = new List<RichTextInterval> { new(left, width) };
            nextBoundary = double.NegativeInfinity;
            movesByLine = false;
            foreach (TextExclusionBounds region in exclusions) {
                if (top - height >= region.Top || top <= region.Bottom) continue;
                if (region.Kind == PdfImageTextWrapKind.TopAndBottom) {
                    nextBoundary = Math.Max(nextBoundary, region.Bottom);
                    intervals = new List<RichTextInterval>();
                    continue;
                }
                // The side the text may use decides how far the exclusion reaches before the row is tested against it.
                (double excludedLeft, double excludedRight) = WidenToTextSide(region.Side, region.Left, region.Right, left, width);
                if (excludedRight <= left || excludedLeft >= left + width) continue;
                if (region.Wrap?.Polygon != null) {
                    foreach ((double Left, double Right) span in GetPolygonTextExclusions(region, top - height, top)) {
                        (double spanLeft, double spanRight) = WidenToTextSide(region.Side, span.Left, span.Right, left, width);
                        if (spanRight <= left || spanLeft >= left + width) continue;
                        movesByLine = true;
                        nextBoundary = Math.Max(nextBoundary, region.Bottom);
                        intervals = SubtractTextExclusion(intervals, spanLeft, spanRight);
                    }
                    continue;
                }
                nextBoundary = Math.Max(nextBoundary, region.Bottom);
                intervals = SubtractTextExclusion(intervals, excludedLeft, excludedRight);
            }
            // A row that nothing obstructs keeps its only interval, however narrow its column is.
            if (!double.IsNegativeInfinity(nextBoundary)) intervals.RemoveAll(slot => slot.Width + RichTextWidthTolerance < MinimumTextGapWidth);
            if (minimumWidth <= 0D || minimumWidth + indent > width) return intervals.Count > 0 ? intervals : null;
            bool indented = indent <= 0D;
            foreach (RichTextInterval slot in intervals) {
                if (!indented && slot.Width - indent <= RichTextWidthTolerance) continue;
                if (slot.Width + RichTextWidthTolerance >= minimumWidth + (indented ? 0D : indent)) return intervals;
                indented = true;
            }
            if (breaksWords && !movesByLine && intervals.Count == 1 && intervals[0].Width - indent > RichTextWidthTolerance) return intervals;
            movesByLine |= breaksWords && intervals.Count > 1;
            return null;
        }

        /// <summary>
        /// Text that wraps on one side of a picture leaves the other side of the row empty: left keeps text
        /// to the picture's left, right to its right, and largest to whichever side of the row has more room.
        /// </summary>
        private static (double Left, double Right) WidenToTextSide(PdfImageTextWrapSide side, double excludedLeft,
            double excludedRight, double rowLeft, double rowWidth) {
            double rowRight = rowLeft + rowWidth;
            if (side == PdfImageTextWrapSide.Largest)
                side = excludedLeft - rowLeft >= rowRight - excludedRight ? PdfImageTextWrapSide.Left : PdfImageTextWrapSide.Right;
            return side switch {
                PdfImageTextWrapSide.Left => (excludedLeft, Math.Max(excludedRight, rowRight)),
                PdfImageTextWrapSide.Right => (Math.Min(excludedLeft, rowLeft), excludedRight),
                _ => (excludedLeft, excludedRight)
            };
        }
    }
}