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
                : ResolveTextRowFrame(left, width, top, height, minimumWidth, around, indent);
            RichTextRowFrame row = Resolve(exclusions);
            double lastGap = Math.Max(0D, top - height - FootnoteBodyBottom - GetClosingContainerPadding());
            if (row.Gap <= lastGap + .001D || top < GetCurrentFramePageStartY() - .001D) return row;
            TextExclusionBounds[] running = CurrentPictureExclusions().Where(picture => !IsOwnStory(picture)).Select(GetPictureTextExclusion).ToArray();
            return running.Length == 0 || Resolve(running).Gap <= lastGap + .001D
                ? row : new RichTextRowFrame(new[] { new RichTextInterval(left, width) }, lastGap);
        }

        private IEnumerable<TextExclusionBounds> GetCurrentPictureTextExclusions() =>
            CurrentPictureExclusions().Select(GetPictureTextExclusion);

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
        /// </summary>
        private static RichTextRowFrame ResolveTextRowFrame(double left, double width, double top,
            double height, double minimumWidth, IReadOnlyList<TextExclusionBounds> exclusions, double indent = 0D) {
            double originalTop = top;
            // A polygon can narrow at every vertex, so it may need a step for each one.
            int attempts = exclusions.Count + 1;
            foreach (TextExclusionBounds region in exclusions) attempts += 2 * (region.Wrap?.Polygon?.Count ?? 0);
            double? blockedByPolygon = null;
            for (int attempt = 0; attempt < attempts; attempt++) {
                if (TryFitTextRow(left, width, top, height, minimumWidth, indent, exclusions,
                    out double nextBoundary, out bool polygonInTheWay) is { } intervals) {
                    // The row resumes as soon as it fits rather than at the step.
                    if (blockedByPolygon is { } blocked) top = ResumeTextRow(blocked, top, ref intervals);
                    return new RichTextRowFrame(intervals, originalTop - top);
                }
                if (double.IsNegativeInfinity(nextBoundary) || nextBoundary >= top)
                    throw new InvalidOperationException("Picture exclusion clearance could not advance.");
                blockedByPolygon = null;
                if (polygonInTheWay) {
                    // Between two steps the extent changes linearly, but the edge that sets it can change
                    // partway, so a concave polygon can leave room between two blocked steps. Probe the
                    // interval in small steps before passing it.
                    int probes = Math.Min(MaximumPolygonRowProbes, Math.Max(1, (int)Math.Ceiling((top - nextBoundary) / PolygonRowProbeStep)));
                    double step = (top - nextBoundary) / probes, last = top;
                    for (int probe = 1; probe < probes; probe++) {
                        double candidate = top - probe * step;
                        if (TryFitTextRow(left, width, candidate, height, minimumWidth, indent, exclusions, out _, out _) is { } found) {
                            double resumed = ResumeTextRow(last, candidate, ref found);
                            return new RichTextRowFrame(found, originalTop - resumed);
                        }
                        last = candidate;
                    }
                    blockedByPolygon = last;
                }
                top = nextBoundary;
            }
            throw new InvalidOperationException("Picture exclusion clearance did not resolve at a finite source boundary.");

            // Bisects between a blocked top and a lower one that fits, to the first top where the row fits.
            double ResumeTextRow(double blocked, double fits, ref List<RichTextInterval> found) {
                for (int step = 0; step < 48 && blocked - fits > .001D; step++) {
                    double middle = (fits + blocked) / 2D;
                    if (TryFitTextRow(left, width, middle, height, minimumWidth, indent, exclusions, out _, out _) is { } fitted) {
                        fits = middle;
                        found = fitted;
                    } else blocked = middle;
                }
                return fits;
            }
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

        /// <summary>
        /// The spacing of the probes between two polygon steps, with a cap per interval so a tall picture
        /// stays bounded; room shorter than a probe step can be missed.
        /// </summary>
        private const double PolygonRowProbeStep = .25D;
        private const int MaximumPolygonRowProbes = 256;

        /// <summary>The narrowest room beside a drawing that Word sets text or an empty line in, at any font size: a quarter of an inch.</summary>
        private const double MinimumTextGapWidth = 18D;

        /// <summary>
        /// Returns the row's free intervals when one fits, else null with the next row top worth trying:
        /// the bottom of a rectangular exclusion, or the next point where a wrap polygon's extent changes.
        /// </summary>
        private static List<RichTextInterval>? TryFitTextRow(double left, double width, double top, double height,
            double minimumWidth, double indent, IReadOnlyList<TextExclusionBounds> exclusions, out double nextBoundary, out bool polygonInTheWay) {
            var intervals = new List<RichTextInterval> { new(left, width) };
            nextBoundary = double.NegativeInfinity;
            polygonInTheWay = false;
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
                    if (GetPolygonTextExclusion(region, top - height, top) is not { } span) continue;
                    (double spanLeft, double spanRight) = WidenToTextSide(region.Side, span.Left, span.Right, left, width);
                    if (spanRight <= left || spanLeft >= left + width) continue;
                    polygonInTheWay = true;
                    nextBoundary = Math.Max(nextBoundary, GetNextPolygonRowTop(region, top, height));
                    intervals = SubtractTextExclusion(intervals, spanLeft, spanRight);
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

        /// <summary>
        /// The highest row top below the current one at which a polygon vertex enters or leaves the row
        /// widened by the wrap distances, or the polygon's bottom.
        /// </summary>
        private static double GetNextPolygonRowTop(TextExclusionBounds region, double top, double height) {
            PdfImageTextExclusion wrap = region.Wrap!;
            double originY = region.Top - region.PictureTopOffset;
            double next = region.Bottom;
            foreach ((double _, double y) in wrap.Polygon!) {
                double vertex = originY - y * region.PictureHeight;
                foreach (double candidate in new[] { vertex - wrap.DistanceBottom, vertex + height + wrap.DistanceTop })
                    if (candidate < top - .001D) next = Math.Max(next, candidate);
            }
            return next;
        }
    }
}