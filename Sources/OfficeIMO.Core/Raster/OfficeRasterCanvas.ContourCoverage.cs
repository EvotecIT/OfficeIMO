#if NET8_0_OR_GREATER
using System.Buffers;
using System.Numerics;
#endif

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    private const int ContourSubScanlines = 8;
    // A row crossed by more vertices than this is sampled at even steps instead of at every vertex height, so an
    // intricate outline costs its crossings rather than its vertices times its crossings.
    private const int MaximumRowVertices = 56;
    private const int DenseContourSubScanlines = 64;
    private const long MaximumContourCrossingWork = 512_000_000L;
    private const long MaximumContourRowCrossingWork = 16_000_000L;
    private const int MaximumRetainedContourCrossings = 1_000_000;

    private void FillContours(IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeColor color, OfficeFillRule fillRule) {
        if (color.A == 0) return;
        FillContourPaint(contours, fillRule, SolidPaint(color));
    }

    /// <summary>Returns a paint callback that the contour filler recognizes as one solid color.</summary>
    internal static Func<double, double, OfficeColor> SolidPaint(OfficeColor color) => new SolidContourPaint(color).Paint;

    private sealed class SolidContourPaint {
        internal SolidContourPaint(OfficeColor color) { Color = color; }
        internal OfficeColor Color { get; }
        internal OfficeColor Paint(double x, double y) => Color;
    }

    /// <summary>
    /// Accumulates horizontal area coverage before painting a pixel once. Vertex heights split
    /// the sub-scanlines, retaining thin horizontal details even between the regular sample rows.
    /// </summary>
    internal void FillContourPaint(IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeFillRule fillRule, Func<double, double, OfficeColor> paint,
        IReadOnlyList<IReadOnlyList<OfficePoint>>? unionContours = null) {
        if (contours == null || contours.Count == 0) return;
        double scaleX = 1D, scaleY = 1D;
        bool scaled = HasCoordinateScale;
        if (scaled) {
            scaleX = CoordinateScaleX;
            scaleY = CoordinateScaleY;
            if (paint.Target is not SolidContourPaint) {
                Func<double, double, OfficeColor> localPaint = paint;
                paint = (x, y) => localPaint(x / scaleX, y / scaleY);
            }
        }
        ContourCoverageWorkspace workspace = TakeContourCoverageWorkspace();
        try {
            FillContourPaint(contours, fillRule, paint, unionContours, workspace, null, scaled, scaleX, scaleY);
        } finally {
            ReturnContourCoverageWorkspace(workspace);
        }
    }

    // Edges are swept in the order of their lower end, so each sub-scanline visits only the
    // edges it crosses. Crossings keep the original arithmetic and are sorted by position,
    // so the accumulated coverage matches a scan over every edge of the pixel row.
    [System.Runtime.CompilerServices.MethodImpl(OfficeHotLoop.Optimized)]
    private void FillContourPaint(
        IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeFillRule fillRule, Func<double, double, OfficeColor> paint,
        IReadOnlyList<IReadOnlyList<OfficePoint>>? unionContours, ContourCoverageWorkspace workspace, IReadOnlyList<ClipContourSource>? intersectionClips = null,
        bool scaled = false, double scaleX = 1D, double scaleY = 1D) {
        double minX = double.PositiveInfinity, maxX = double.NegativeInfinity;
        workspace.BoundaryCount = workspace.EdgeCount = 0;
        if (!CollectContourEdges(contours, 0, workspace, scaled, scaleX, scaleY, ref minX, ref maxX)) return;
        if (unionContours != null && !CollectContourEdges(unionContours, 1, workspace, scaled, scaleX, scaleY, ref minX, ref maxX)) return;
        if (intersectionClips != null) for (int clip = 1; clip < intersectionClips.Count; clip++) {
            if (!CollectContourEdges(intersectionClips[clip].Contours, clip, workspace, scaled, scaleX, scaleY, ref minX, ref maxX)) return;
        }
        if (workspace.BoundaryCount + workspace.EdgeCount == 0 || maxX <= 0D || minX >= Width) return;
        int edgeCount = workspace.EdgeCount;
        ContourEdge[] edges = workspace.Edges;
        double[] edgeLows = workspace.EdgeLows;
        // Sort indices rather than the edges themselves; the permutation is the same, without moving each edge.
        int[] edgeOrder = workspace.EdgeOrder(edgeCount);
        Array.Sort(edgeLows, edgeOrder, 0, edgeCount);
        double[] boundaries = workspace.ReserveBoundaries(edgeCount);
        int boundaryCount = MergeDistinctContourBoundaries(boundaries, workspace.BoundaryCount, edgeLows, edgeCount);
        double minY = boundaries[0], maxY = boundaries[boundaryCount - 1];
        if (maxY <= 0D || minY >= Height) return;
        int left = (int)Math.Max(0D, Math.Floor(minX));
        int right = (int)Math.Min(Width - 1D, Math.Ceiling(maxX) - 1D);
        int top = (int)Math.Max(0D, Math.Floor(minY));
        int bottom = (int)Math.Min(Height - 1D, Math.Ceiling(maxY) - 1D);
        // Pixels outside the clip never show, so a page-sized shape under a small clip costs the clip.
        _clipRegion?.NarrowPixels(ref left, ref top, ref right, ref bottom, _cancellationToken);
        if (right < left || bottom < top) return;
        // Every sample visits the edges it crosses, so the visible edge heights give the least work of the shape. One whose
        // lower bound exceeds the limit is rejected before any row is painted rather than after most of the work is spent.
        if (EstimateContourCrossings(edges, edgeCount, top, bottom + 1D) > MaximumContourCrossingWork) {
            throw new OfficeRasterWorkLimitException("Contour coverage work exceeds the rasterization limit.");
        }
        _transformedTextBudget.ChargePaintPixels((long)(right - left + 1) * (bottom - top + 1));
        int tileLength = Math.Min(right - left + 1, MaximumContourCoverageTileWidth);
        bool singleTile = right - left + 1 == tileLength;
        bool singleNonZeroShape = fillRule == OfficeFillRule.NonZero && unionContours == null && intersectionClips == null;
        OfficeColor? solid = paint.Target is SolidContourPaint solidPaint ? solidPaint.Color : null;
#if NET8_0_OR_GREATER
        double[] coverage = ArrayPool<double>.Shared.Rent(tileLength);
#else
        double[] coverage = new double[tileLength];
#endif
        try {
            int[]? clipWindings = intersectionClips != null ? workspace.RentClipWindings(intersectionClips.Count) : null;
            int nextEdge = 0, activeCount = 0, boundaryIndex = 0;
            int scanlineCount = 0, rowCrossingCount = 0;
            long crossingWork = 0L;
            // The coverage left by the previous row also holds for a row without vertices when only vertical edges
            // cross both, as in the body of a rectangle.
            bool coverageRepeats = false;
            // The columns between the outermost crossings of the row. Coverage is zero everywhere else, so a long thin
            // outline costs the pixels it touches rather than its whole width on every row.
            int touchedLeft = left, touchedRight = left - 1;
            Array.Clear(coverage, 0, tileLength);
            for (int y = top; y <= bottom; y++) {
                _cancellationToken.ThrowIfCancellationRequested();
                int previousBoundaryIndex = boundaryIndex;
                while (boundaryIndex < boundaryCount && boundaries[boundaryIndex] <= y) boundaryIndex++;
                int vertexStart = boundaryIndex;
                while (boundaryIndex < boundaryCount && boundaries[boundaryIndex] < y + 1D) boundaryIndex++;
                bool repeatedRow = coverageRepeats && boundaryIndex == previousBoundaryIndex;
                double[] rowBoundaries = workspace.RowBoundaries(ContourSubScanlines + 1 + boundaryIndex - vertexStart);
                int rowBoundaryCount = repeatedRow ? ContourSubScanlines + 1
                    : MergeRowBoundaries(y, boundaries, vertexStart, boundaryIndex, rowBoundaries);
                if (repeatedRow) {
                    if (scanlineCount > 0) PaintCoverageRow(y, left, touchedLeft, touchedRight, coverage, solid, paint);
                    continue;
                }
                scanlineCount = rowCrossingCount = 0;
                if (singleTile && touchedRight >= touchedLeft) Array.Clear(coverage, touchedLeft - left, touchedRight - touchedLeft + 1);
                double rowLeft = right + 1D, rowRight = left;
                bool uniformRow = singleTile && intersectionClips == null;
                int retainedCrossings = 0;
                long rowWork = 0L;
                for (int index = 1; index < rowBoundaryCount; index++) {
                    double low = rowBoundaries[index - 1], high = rowBoundaries[index];
                    if (high <= low) continue;
                    double sample = (low + high) / 2D;
                    int visitedEdges = activeCount;
                    if (nextEdge == edgeCount || edgeLows[nextEdge] > sample) {
                        // Most samples start no edge.
                        activeCount = ComputeCrossings(edges, workspace.Active, 0, activeCount, workspace.Active, sample);
                    } else {
                        int firstNew = activeCount;
                        while (nextEdge < edgeCount && edgeLows[nextEdge] <= sample) {
                            ContourCrossing[] grown = workspace.ActiveCrossings(activeCount + 1);
                            grown[activeCount++] = new ContourCrossing(0D, edgeOrder[nextEdge++], 0);
                        }
                        visitedEdges = activeCount;
                        activeCount = UpdateActiveCrossings(edges, workspace.Active, activeCount, firstNew, sample,
                            workspace.AddedCrossings(activeCount - firstNew));
                    }
                    rowWork += visitedEdges;
                    if (rowWork > MaximumContourRowCrossingWork || rowWork > MaximumContourCrossingWork - crossingWork) {
                        throw new OfficeRasterWorkLimitException("Contour coverage work exceeds the rasterization limit.");
                    }
                    ContourCrossing[] crossings = workspace.Active;
                    if (activeCount >= 2) {
                        // Crossings are ordered, so the first and last bound every interval of the sample.
                        if (crossings[0].X < rowLeft) rowLeft = crossings[0].X;
                        if (crossings[activeCount - 1].X > rowRight) rowRight = crossings[activeCount - 1].X;
                        // Only a shape wider than one tile keeps the crossings of every sample.
                        if (!singleTile) {
                            if (activeCount > MaximumRetainedContourCrossings - retainedCrossings) {
                                throw new OfficeRasterWorkLimitException("Contour coverage intersections exceed the rasterization limit.");
                            }
                            retainedCrossings += activeCount;
                        }
                        // Ordinary glyphs fit one tile. Accumulate in the same
                        // scanline order without retaining every sample's crossings;
                        // wide shapes still need those samples for subsequent tiles.
                        // Sloped edges move between samples, so such a row cannot repeat its first sample.
                        if (uniformRow && scanlineCount == 0 && !HasOnlyVerticalEdges(edges, crossings, activeCount)) uniformRow = false;
                        if (singleTile && uniformRow) {
                            // Rows whose samples all cross the same edges at the same positions, such as
                            // rectangles, are summed once per pixel after the row.
                            if (scanlineCount == 0 || SameContourCrossings(workspace.RowCrossingBuffer, rowCrossingCount, crossings, activeCount, edges)) {
                                if (scanlineCount == 0) {
                                    Array.Copy(crossings, 0, workspace.RowCrossings(activeCount), 0, activeCount);
                                    rowCrossingCount = activeCount;
                                }
                                workspace.AddScanline(ref scanlineCount, high - low, 0, rowCrossingCount);
                                continue;
                            }
                            uniformRow = false;
                            for (int scanline = 0; scanline < scanlineCount; scanline++) {
                                AccumulateContourIntervals(workspace.RowCrossingBuffer, 0, rowCrossingCount, edges, fillRule,
                                    left, right, workspace.Scanlines[scanline].Weight, coverage, null, null, singleNonZeroShape);
                            }
                            scanlineCount = 0;
                        }
                        if (singleTile && singleNonZeroShape) {
                            AccumulateNonZeroIntervals(crossings.AsSpan(0, activeCount), left, right, high - low, coverage);
                        } else if (singleTile) {
                            AccumulateContourIntervals(crossings, 0, activeCount, edges, fillRule,
                                left, right, high - low, coverage, intersectionClips, clipWindings, singleNonZeroShape);
                        } else {
                            workspace.AddScanline(ref scanlineCount, high - low, rowCrossingCount, activeCount);
                            ContourCrossing[] rowCrossings = workspace.RowCrossings(rowCrossingCount + activeCount);
                            Array.Copy(crossings, 0, rowCrossings, rowCrossingCount, activeCount);
                            rowCrossingCount += activeCount;
                        }
                    }
                }
                crossingWork += rowWork;
                _transformedTextBudget.ChargePaintCrossings(rowWork);
                coverageRepeats = uniformRow && boundaryIndex == vertexStart && HasOnlyVerticalEdges(edges, workspace.Active, activeCount);
                if (uniformRow && scanlineCount > 0) {
                    AccumulateUniformContourIntervals(workspace, rowCrossingCount, scanlineCount, edges, fillRule, left, right, coverage);
                }
                touchedLeft = (int)Math.Max(left, Math.Floor(rowLeft));
                touchedRight = (int)Math.Min(right, Math.Ceiling(rowRight) - 1D);
                for (int tileLeft = left; tileLeft <= right; tileLeft += tileLength) {
                    int tileRight = Math.Min(right, tileLeft + tileLength - 1);
                    int firstColumn = Math.Max(tileLeft, touchedLeft), lastColumn = Math.Min(tileRight, touchedRight);
                    if (lastColumn < firstColumn) continue;
                    if (!singleTile) {
                        Array.Clear(coverage, firstColumn - tileLeft, lastColumn - firstColumn + 1);
                        for (int scanline = 0; scanline < scanlineCount; scanline++) {
                            (double weight, int start, int length) = workspace.Scanlines[scanline];
                            AccumulateContourIntervals(workspace.RowCrossingBuffer, start, length, edges, fillRule, tileLeft, tileRight, weight, coverage,
                                intersectionClips, clipWindings, singleNonZeroShape);
                        }
                    }
                    PaintCoverageRow(y, tileLeft, firstColumn, lastColumn, coverage, solid, paint);
                }
            }
        } finally {
#if NET8_0_OR_GREATER
            ArrayPool<double>.Shared.Return(coverage);
#endif
        }
    }

    private static double EstimateContourCrossings(ContourEdge[] edges, int edgeCount, double top, double bottom) {
        double crossings = 0D;
        for (int index = 0; index < edgeCount; index++) {
            ref readonly ContourEdge edge = ref edges[index];
            double visible = Math.Min(edge.High, bottom) - Math.Max(edge.High - Math.Abs(edge.DeltaY), top);
            if (visible > 0D) crossings += visible * ContourSubScanlines;
        }
        return crossings;
    }

    // Paints the given columns of a row whose first coverage value belongs to column tileLeft.
    private void PaintCoverageRow(int y, int tileLeft, int firstColumn, int lastColumn, double[] coverage, OfficeColor? solid, Func<double, double, OfficeColor> paint) {
        if (solid.HasValue) {
            BlendSolidCoverage(y, tileLeft, firstColumn, lastColumn, coverage, solid.Value);
            return;
        }
        for (int x = firstColumn; x <= lastColumn; x++) {
            double value = coverage[x - tileLeft];
            if (value > 0D) BlendPixel(x, y, ApplyCoverage(paint(x + 0.5D, y + 0.5D), Math.Min(1D, value)));
        }
    }

    private static bool HasOnlyVerticalEdges(ContourEdge[] edges, ContourCrossing[] active, int activeCount) {
        for (int index = 0; index < activeCount; index++) if (edges[active[index].Edge].DeltaX != 0D) return false;
        return true;
    }

    /// <summary>Blends one row of solid-color coverage, checking cancellation once for the row.</summary>
    private void BlendSolidCoverage(int y, int tileLeft, int firstColumn, int lastColumn, double[] coverage, OfficeColor color) {
        _cancellationToken.ThrowIfCancellationRequested();
        OfficeRasterImage? image = _image;
        bool unclipped = _clipRegion == null;
        int openLeft = firstColumn, openRight = lastColumn;
        if (image != null && color.A != 0 && (uint)y < (uint)image.Height && lastColumn < image.Width &&
            (unclipped || _clipRegion!.TryGetUnclippedColumns(y, ref openLeft, ref openRight))) {
            BlendOpenCoverage(image, y, tileLeft, openLeft, openRight, coverage, color, _solidBlendCache ??= new SolidBlendCache());
            if (unclipped) return;
        } else {
            openRight = openLeft - 1;
        }
        for (int x = firstColumn; x <= lastColumn; x++) {
            if (x == openLeft && openRight >= openLeft) { x = openRight; continue; }
            double value = coverage[x - tileLeft];
            if (!(value > 0D)) continue;
            OfficeColor source = ApplyCoverage(color, Math.Min(1D, value));
            if (unclipped && image != null) {
                image.BlendPixel(x, y, source);
                continue;
            }
            double clip = GetClipCoverage(x, y);
            if (clip <= 0D) continue;
            if (clip < 1D) source = ApplyCoverage(source, clip);
            if (image != null) image.BlendPixel(x, y, source);
            else _target!.BlendPixel(x, y, source);
        }
    }

    private SolidBlendCache? _solidBlendCache;

    // Full coverage of an opaque color replaces the pixel, as BlendPixel does, so runs of it are
    // stored directly; partial coverage still blends.
    private static void BlendOpenCoverage(OfficeRasterImage image, int y, int tileLeft, int firstColumn, int lastColumn, double[] coverage, OfficeColor color,
        SolidBlendCache cache) {
        byte[] pixels = image.PixelBuffer;
        int rowOffset = y * image.Width * 4;
        cache.Use(color);
        for (int x = firstColumn; x <= lastColumn; x++) {
            double value = coverage[x - tileLeft];
            if (!(value > 0D)) {
#if NET8_0_OR_GREATER
                // The inside of an outline is one long gap; positive zero has no bits set.
                ReadOnlySpan<long> rest = System.Runtime.InteropServices.MemoryMarshal.Cast<double, long>(
                    coverage.AsSpan(x - tileLeft, lastColumn - x + 1));
                int gap = rest.IndexOfAnyExcept(0L);
                if (gap < 0) return;
                if (gap > 0) x += gap - 1;
#endif
                continue;
            }
            if (value < 0.999D) {
                OfficeColor source = ApplyCoverage(color, value);
                if (source.A == 0) continue;
                int offset = rowOffset + x * 4;
                WritePixel(pixels, offset, cache.Blend(image, x, y, source, ReadPixel(pixels, offset)));
                continue;
            }
            int end = x + 1;
            while (end <= lastColumn && coverage[end - tileLeft] >= 0.999D) end++;
            if (color.A == 255) {
                FillOpaqueRun(pixels, rowOffset + x * 4, end - x, color);
            } else {
                // A translucent fill over equal pixels, such as a page background, blends once for all of them.
                for (int next; x < end; x = next) {
                    uint target = ReadPixel(pixels, rowOffset + x * 4);
                    for (next = x + 1; next < end && ReadPixel(pixels, rowOffset + next * 4) == target;) next++;
                    uint blended = cache.Blend(image, x, y, color, target);
                    FillOpaqueRun(pixels, rowOffset + x * 4, next - x,
                        OfficeColor.FromRgba((byte)blended, (byte)(blended >> 8), (byte)(blended >> 16), (byte)(blended >> 24)));
                }
            }
            x = end - 1;
        }
    }

    private static uint ReadPixel(byte[] pixels, int offset) =>
        (uint)pixels[offset] | (uint)pixels[offset + 1] << 8 | (uint)pixels[offset + 2] << 16 | (uint)pixels[offset + 3] << 24;

    private static void WritePixel(byte[] pixels, int offset, uint value) {
        pixels[offset] = (byte)value; pixels[offset + 1] = (byte)(value >> 8);
        pixels[offset + 2] = (byte)(value >> 16); pixels[offset + 3] = (byte)(value >> 24);
    }

    /// <summary>
    /// Remembers, for one paint color, the pixel each partial-coverage alpha produced over a given
    /// background pixel. A blend depends only on those three values, so text antialiasing and translucent fills over
    /// a uniform background reuse the result instead of repeating the floating-point blend for every pixel.
    /// </summary>
    private sealed class SolidBlendCache {
        private readonly uint[] _targets = new uint[256];
        private readonly uint[] _results = new uint[256];
        private readonly bool[] _filled = new bool[256];
        private OfficeColor _color;
        private bool _hasColor;

        internal void Use(OfficeColor color) {
            if (_hasColor && _color.Equals(color)) return;
            Array.Clear(_filled, 0, _filled.Length);
            _color = color;
            _hasColor = true;
        }

        /// <summary>Returns what BlendPixel makes of the pixel, which holds <paramref name="target"/>.</summary>
        internal uint Blend(OfficeRasterImage image, int x, int y, OfficeColor source, uint target) {
            int alpha = source.A;
            if (_filled[alpha] && _targets[alpha] == target) return _results[alpha];
            image.BlendPixel(x, y, source);
            _targets[alpha] = target;
            _filled[alpha] = true;
            return _results[alpha] = ReadPixel(image.PixelBuffer, (y * image.Width + x) * 4);
        }
    }

    private static void FillOpaqueRun(byte[] pixels, int offset, int count, OfficeColor color) {
#if NET8_0_OR_GREATER
        Span<byte> first = pixels.AsSpan(offset, 4);
        first[0] = color.R; first[1] = color.G; first[2] = color.B; first[3] = color.A;
        uint packed = System.Runtime.InteropServices.MemoryMarshal.Read<uint>(first);
        System.Runtime.InteropServices.MemoryMarshal.Cast<byte, uint>(pixels.AsSpan(offset, count * 4)).Fill(packed);
#else
        for (int end = offset + count * 4; offset < end; offset += 4) {
            pixels[offset] = color.R; pixels[offset + 1] = color.G; pixels[offset + 2] = color.B; pixels[offset + 3] = color.A;
        }
#endif
    }

    // Retire edges that end at or below the sample, compute the remaining crossings, and keep them
    // ordered by position. Consecutive samples change the order only slightly, so a pass that finds
    // the existing crossings still in order skips sorting them. Edges activated for this sample (from
    // firstNew on) are sorted among themselves and merged in, instead of each walking the whole list.
    // Crossings at equal positions may end up in a different order; coverage only depends on positions.
    private static int UpdateActiveCrossings(ContourEdge[] edges, ContourCrossing[] active, int activeCount, int firstNew,
        double sample, ContourCrossing[] added) {
        int count = ComputeCrossings(edges, active, 0, firstNew, active, sample);
        if (firstNew == activeCount) return count;
        int addedCount = ComputeCrossings(edges, active, firstNew, activeCount, added, sample);
        // Merge from the back so each existing crossing moves at most once.
        int existing = count - 1, next = addedCount - 1, target = count + addedCount - 1;
        while (next >= 0) {
            if (existing >= 0 && active[existing].X > added[next].X) active[target--] = active[existing--];
            else active[target--] = added[next--];
        }
        return count + addedCount;
    }

    // Writes the crossings of the still-active edges among source[start, end) to the front of target, sorted.
    [System.Runtime.CompilerServices.MethodImpl(OfficeHotLoop.Optimized)]
    private static int ComputeCrossings(ContourEdge[] edges, ContourCrossing[] source, int start, int end,
        ContourCrossing[] target, double sample) {
        int count = 0;
        bool ordered = true;
        double previous = double.NegativeInfinity;
        for (int index = start; index < end; index++) {
            int edgeIndex = source[index].Edge;
            ref readonly ContourEdge edge = ref edges[edgeIndex];
            if (edge.High <= sample) continue;
            double x = edge.StartX + (sample - edge.StartY) * edge.DeltaX / edge.DeltaY;
            target[count++] = new ContourCrossing(x, edgeIndex, edge.WindingDelta);
            if (x < previous) ordered = false;
            previous = x;
        }
        // Positions never contain NaN: every term is finite and the edge height is non-zero.
        if (!ordered) InsertionSortCrossings(target, count);
        return count;
    }

    private static void InsertionSortCrossings(ContourCrossing[] crossings, int count) {
        int moves = 0, moveBudget = 8 * count + 64;
        for (int index = 1; index < count; index++) {
            ContourCrossing item = crossings[index];
            int target = index - 1;
            if (crossings[target].X <= item.X) continue;
            while (target >= 0 && crossings[target].X > item.X) {
                crossings[target + 1] = crossings[target];
                target--;
                moves++;
            }
            crossings[target + 1] = item;
            if (moves > moveBudget) {
                SortCrossings(crossings, count);
                break;
            }
        }
    }

    private static void SortCrossings(ContourCrossing[] crossings, int count) {
#if NET8_0_OR_GREATER
        crossings.AsSpan(0, count).Sort(ContourCrossingComparer.Comparison);
#else
        Array.Sort(crossings, 0, count, ContourCrossingComparer.Instance);
#endif
    }

    // Returns every distinct vertex height in order. The lower ends of the edges are sorted already and cover
    // most vertices, so only the collected rest needs sorting before both are merged from the back.
    private static int MergeDistinctContourBoundaries(double[] boundaries, int length, double[] edgeLows, int edgeCount) {
        Array.Sort(boundaries, 0, length);
        int rest = length - 1, low = edgeCount - 1;
        length += edgeCount;
        for (int target = length - 1; low >= 0; target--) {
            boundaries[target] = rest >= 0 && boundaries[rest] > edgeLows[low] ? boundaries[rest--] : edgeLows[low--];
        }
        int count = 0;
        for (int index = 0; index < length; index++) {
            double value = boundaries[index];
            if (count == 0 || value != boundaries[count - 1]) boundaries[count++] = value;
        }
        return count;
    }

    // The regular samples and the vertex heights inside the row are each ordered, so a merge
    // yields the same distinct sorted boundaries as sorting their concatenation.
    private static int MergeRowBoundaries(int y, double[] vertices, int vertexStart, int vertexEnd, double[] row) {
        int count = 0, sample = 0, vertex = vertexStart, regularSamples = ContourSubScanlines;
        if (vertexEnd - vertexStart > MaximumRowVertices) {
            vertex = vertexEnd;
            regularSamples = DenseContourSubScanlines;
        }
        double regular = y;
        while (sample <= regularSamples || vertex < vertexEnd) {
            double value;
            if (vertex >= vertexEnd || (sample <= regularSamples && regular <= vertices[vertex])) {
                value = regular;
                sample++;
                regular = y + sample / (double)regularSamples;
            } else {
                value = vertices[vertex++];
            }
            if (count == 0 || value != row[count - 1]) row[count++] = value;
        }
        return count;
    }

    private bool CollectContourEdges(IReadOnlyList<IReadOnlyList<OfficePoint>> contours, int group, ContourCoverageWorkspace workspace,
        bool scaled, double scaleX, double scaleY, ref double minX, ref double maxX) {
        // Keep the shapes in source order without copying their contour lists
        // or boxing interface-backed point enumerators for every painted glyph.
        for (int contourIndex = 0; contourIndex < contours.Count; contourIndex++) {
            _cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<OfficePoint> contour = contours[contourIndex];
            int pointCount = contour.Count;
            if (pointCount < 3) continue;
            double[] boundaries = workspace.ReserveBoundaries(pointCount);
            int boundaryCount = workspace.BoundaryCount;
            OfficePoint first = default, start = default;
            // A vertex that is the lower end of an edge is covered by that edge's sort key.
            bool firstIsLow = false, startIsLow = false;
            for (int pointIndex = 0; pointIndex < pointCount; pointIndex++) {
                OfficePoint point = contour[pointIndex];
                if (scaled) point = new OfficePoint(point.X * scaleX, point.Y * scaleY);
                if (!IsFinite(point.X) || !IsFinite(point.Y)) return false;
                minX = Math.Min(minX, point.X);
                maxX = Math.Max(maxX, point.X);
                if (pointIndex == 0) {
                    first = point;
                } else {
                    workspace.AddEdge(start, point, group);
                    if (pointIndex == 1) firstIsLow = start.Y < point.Y;
                    else if (!startIsLow && !(start.Y < point.Y)) boundaries[boundaryCount++] = start.Y;
                    startIsLow = point.Y < start.Y;
                }
                start = point;
            }
            workspace.AddEdge(start, first, group);
            if (!startIsLow && !(start.Y < first.Y)) boundaries[boundaryCount++] = start.Y;
            if (!firstIsLow && !(first.Y < start.Y)) boundaries[boundaryCount++] = first.Y;
            workspace.BoundaryCount = boundaryCount;
        }
        return true;
    }

    private struct ContourEdge {
        internal ContourEdge(OfficePoint start, OfficePoint end, int group) {
            StartX = start.X;
            StartY = start.Y;
            DeltaX = end.X - start.X;
            DeltaY = end.Y - start.Y;
            High = Math.Max(start.Y, end.Y);
            WindingDelta = start.Y < end.Y ? 1 : -1;
            Group = group;
        }
        internal double StartX;
        internal double StartY;
        internal double DeltaX;
        internal double DeltaY;
        internal double High;
        internal int WindingDelta;
        internal int Group;
    }

    private static void AccumulateContourIntervals(ContourCrossing[] crossings, int startIndex, int count, ContourEdge[] edges, OfficeFillRule rule,
        int left, int right, double weight, double[] coverage, IReadOnlyList<ClipContourSource>? intersectionClips, int[]? clipWindings,
        bool singleNonZeroShape) {
        if (intersectionClips != null) {
            AccumulateClipIntersection(crossings, startIndex, count, edges, intersectionClips, clipWindings!, left, right, weight, coverage);
            return;
        }
        if (singleNonZeroShape) {
            AccumulateNonZeroIntervals(crossings.AsSpan(startIndex, count), left, right, weight, coverage);
            return;
        }
        int winding = 0, secondWinding = 0, index = startIndex;
        int endIndex = startIndex + count;
        double previous = crossings[index].X;
        while (index < endIndex) {
            double x = crossings[index].X;
            bool inside = rule == OfficeFillRule.NonZero ? winding != 0 || secondWinding != 0 : (winding & 1) != 0 || (secondWinding & 1) != 0;
            if (inside && x > previous) AccumulateInterval(Math.Max(left, previous), Math.Min(right + 1D, x), left, weight, coverage);
            do {
                ref readonly ContourEdge edge = ref edges[crossings[index].Edge];
                int delta = rule == OfficeFillRule.NonZero ? edge.WindingDelta : 1;
                if (edge.Group == 1) secondWinding += delta;
                else winding += delta;
                index++;
            } while (index < endIndex && Math.Abs(crossings[index].X - x) <= ContourCrossingTolerance);
            previous = x;
        }
    }

    // The common case of one shape filled by the non-zero rule: the crossings carry all it needs, already in order.
    [System.Runtime.CompilerServices.MethodImpl(OfficeHotLoop.Optimized)]
    private static void AccumulateNonZeroIntervals(ReadOnlySpan<ContourCrossing> crossings, int left, int right, double weight, double[] coverage) {
        double limit = right + 1D, previous = 0D;
        int winding = 0, index = 0;
        while (index < crossings.Length) {
            double x = crossings[index].X;
            if (winding != 0 && x > previous) {
                double start = previous < left ? left : previous, end = x > limit ? limit : x;
                int pixel = (int)start;
                // Most intervals of small text start and end inside one pixel.
                if (end > start && end <= pixel + 1D) {
                    coverage[pixel - left] += (end - start) * weight;
                } else if (end > start && end - pixel <= 6D) {
                    // The stems of ordinary text cover a few pixels: one part, whole pixels, and another part.
                    int column = pixel - left;
                    double next = pixel + 1D;
                    coverage[column++] += (next - start) * weight;
                    for (next += 1D; next <= end; next += 1D) coverage[column++] += weight;
                    if (end > next - 1D) coverage[column] += (end - (next - 1D)) * weight;
                } else {
                    AccumulateInterval(start, end, left, weight, coverage);
                }
            }
            do {
                winding += crossings[index].WindingDelta;
                index++;
            } while (index < crossings.Length && crossings[index].X - x <= ContourCrossingTolerance);
            previous = x;
        }
    }

    private static bool SameContourCrossings(ContourCrossing[] first, int firstCount, ContourCrossing[] crossings, int count, ContourEdge[] edges) {
        if (firstCount != count) return false;
        for (int index = 0; index < count; index++) {
            if (first[index].X != crossings[index].X) return false;
            ref readonly ContourEdge a = ref edges[first[index].Edge];
            ref readonly ContourEdge b = ref edges[crossings[index].Edge];
            if (a.WindingDelta != b.WindingDelta || a.Group != b.Group) return false;
        }
        return true;
    }

    // Every buffered sample has the same intervals. A pixel inside an interval receives each sample's
    // weight in order, so all of them get the same running sum; boundary pixels replay their pieces
    // sample by sample, exactly as AccumulateContourIntervals would.
    private static void AccumulateUniformContourIntervals(ContourCoverageWorkspace workspace, int crossingCount, int scanlineCount,
        ContourEdge[] edges, OfficeFillRule rule, int left, int right, double[] coverage) {
        (double Weight, int Start, int Count)[] scanlines = workspace.Scanlines;
        if (scanlineCount == 1) {
            AccumulateContourIntervals(workspace.RowCrossingBuffer, 0, crossingCount, edges, rule, left, right, scanlines[0].Weight, coverage, null, null, false);
            return;
        }
        int intervalCount = CollectContourIntervals(workspace, crossingCount, edges, rule, left, right);
        double[] intervals = workspace.Intervals;
        for (int scanline = 0; scanline < scanlineCount; scanline++) {
            double weight = scanlines[scanline].Weight;
            for (int interval = 0; interval < intervalCount; interval++) {
                double start = intervals[interval * 2], end = intervals[interval * 2 + 1];
                int pixel = (int)Math.Floor(start), last = (int)Math.Ceiling(end) - 1;
                int innerFirst = (int)Math.Ceiling(start), innerLast = (int)Math.Floor(end) - 1;
                for (; pixel <= last; pixel++) {
                    if (pixel >= innerFirst && pixel <= innerLast) {
                        pixel = innerLast;
                        continue;
                    }
                    coverage[pixel - left] += (Math.Min(end, pixel + 1D) - Math.Max(start, pixel)) * weight;
                }
            }
        }
        double sum = 0D;
        for (int scanline = 0; scanline < scanlineCount; scanline++) sum += scanlines[scanline].Weight;
        for (int interval = 0; interval < intervalCount; interval++) {
            double start = intervals[interval * 2], end = intervals[interval * 2 + 1];
            int innerFirst = (int)Math.Ceiling(start), innerLast = (int)Math.Floor(end) - 1;
            for (int pixel = innerFirst; pixel <= innerLast; pixel++) coverage[pixel - left] = sum;
        }
    }

    // The intervals AccumulateContourIntervals paints for one sample, clipped to the fill bounds.
    private static int CollectContourIntervals(ContourCoverageWorkspace workspace, int count, ContourEdge[] edges, OfficeFillRule rule, int left, int right) {
        ContourCrossing[] crossings = workspace.RowCrossingBuffer;
        int winding = 0, secondWinding = 0, index = 0, intervals = 0;
        double previous = crossings[0].X;
        while (index < count) {
            double x = crossings[index].X;
            bool inside = rule == OfficeFillRule.NonZero ? winding != 0 || secondWinding != 0 : (winding & 1) != 0 || (secondWinding & 1) != 0;
            if (inside && x > previous) {
                double start = Math.Max(left, previous), end = Math.Min(right + 1D, x);
                if (end > start) {
                    double[] buffer = workspace.ReserveIntervals(intervals + 1);
                    buffer[intervals * 2] = start;
                    buffer[intervals * 2 + 1] = end;
                    intervals++;
                }
            }
            do {
                ref readonly ContourEdge edge = ref edges[crossings[index].Edge];
                int delta = rule == OfficeFillRule.NonZero ? edge.WindingDelta : 1;
                if (edge.Group == 1) secondWinding += delta;
                else winding += delta;
                index++;
            } while (index < count && Math.Abs(crossings[index].X - x) <= ContourCrossingTolerance);
            previous = x;
        }
        return intervals;
    }

    /// <summary>Adds the area of one horizontal interval, weighted by its sub-scanline height, to the covered pixels.</summary>
    [System.Runtime.CompilerServices.MethodImpl(OfficeHotLoop.Optimized)]
    private static void AccumulateInterval(double start, double end, int left, double weight, double[] coverage) {
        if (!(end > start)) return;
        // Intervals are clipped to the canvas, so a cast rounds down.
        int pixel = (int)start;
        // Glyph edges and stroke pieces mostly leave intervals inside one pixel.
        if (end <= pixel + 1D) {
            coverage[pixel - left] += (end - start) * weight;
            return;
        }
        int whole = (int)end, last = end > whole ? whole : whole - 1;
        // Pixels wholly inside the interval add exactly (pixel + 1 - pixel) * weight, which is the weight itself.
        int innerFirst = start > pixel ? pixel + 1 : pixel, innerLast = whole - 1;
        for (; pixel <= last && pixel < innerFirst; pixel++) {
            coverage[pixel - left] += (Math.Min(end, pixel + 1D) - Math.Max(start, pixel)) * weight;
        }
        int innerEnd = Math.Min(last, innerLast);
        if (pixel <= innerEnd) {
            AddWeight(coverage, pixel - left, innerEnd - pixel + 1, weight);
            pixel = innerEnd + 1;
        }
        for (; pixel <= last; pixel++) {
            coverage[pixel - left] += (Math.Min(end, pixel + 1D) - Math.Max(start, pixel)) * weight;
        }
    }

    private static void AddWeight(double[] coverage, int start, int length, double weight) {
        int index = start, end = start + length;
        if (length <= 4) {
            for (; index < end; index++) coverage[index] += weight;
            return;
        }
#if NET8_0_OR_GREATER
        if (Vector.IsHardwareAccelerated && length >= Vector<double>.Count) {
            var increment = new Vector<double>(weight);
            Span<double> span = coverage.AsSpan(start, length);
            int vectorEnd = length - Vector<double>.Count;
            int offset = 0;
            for (; offset <= vectorEnd; offset += Vector<double>.Count) {
                Span<double> slice = span.Slice(offset, Vector<double>.Count);
                (new Vector<double>(slice) + increment).CopyTo(slice);
            }
            index = start + offset;
        }
#endif
        for (; index < end; index++) coverage[index] += weight;
    }

    private readonly struct ContourCrossing {
        internal ContourCrossing(double x, int edge, int windingDelta) { X = x; Edge = edge; WindingDelta = windingDelta; }
        internal double X { get; }
        internal int Edge { get; }
        /// <summary>Direction of the crossed edge, set once the position is computed.</summary>
        internal int WindingDelta { get; }
    }

    private sealed class ContourCrossingComparer : IComparer<ContourCrossing> {
        internal static readonly ContourCrossingComparer Instance = new ContourCrossingComparer();
#if NET8_0_OR_GREATER
        internal static readonly Comparison<ContourCrossing> Comparison = Instance.Compare;
#endif
        public int Compare(ContourCrossing x, ContourCrossing y) => x.X.CompareTo(y.X);
    }
}
