namespace OfficeIMO.Drawing;

/// <summary>Shared stroke-outline geometry for raster and native document painting.</summary>
internal static partial class OfficeStrokeGeometry {
    /// <summary>Converts physical flattening density to local coordinates, including affine shear.</summary>
    internal static double LocalFlatteningDensity(OfficeTransform? transform, double pixelsPerUnit) {
        if (!transform.HasValue) return pixelsPerUnit;
        OfficeTransform value = transform.Value;
        double maximum = Math.Max(Math.Max(Math.Abs(value.M11), Math.Abs(value.M12)),
            Math.Max(Math.Abs(value.M21), Math.Abs(value.M22)));
        if (maximum == 0D) return pixelsPerUnit;
        double a = value.M11 / maximum, b = value.M12 / maximum;
        double c = value.M21 / maximum, d = value.M22 / maximum;
        double density = pixelsPerUnit * maximum * Math.Sqrt(a * a + b * b + c * c + d * d);
        return double.IsInfinity(density) ? double.MaxValue : density;
    }

    internal static IReadOnlyList<OfficeFlattenedPathContour> FlattenShape(OfficeShape shape, double pixelsPerUnit, bool boundCurveExpansion = false) =>
        FlattenShape(shape, pixelsPerUnit, int.MaxValue, boundCurveExpansion);

    internal static IReadOnlyList<OfficeFlattenedPathContour> FlattenShape(OfficeShape shape, double pixelsPerUnit,
        int maximumPoints, bool boundCurveExpansion = false) {
        if (shape.Kind == OfficeShapeKind.Path) return boundCurveExpansion
            ? OfficePathFlattener.FlattenStrokeProjection(shape.PathCommands, pixelsPerUnit, maximumPoints)
            : OfficePathFlattener.FlattenWithinPointLimit(shape.PathCommands, 0D, 0D, 1D, maximumPoints, pixelsPerUnit: pixelsPerUnit);
        if (shape.Points.Count > maximumPoints) throw new InvalidOperationException("Shape projection exceeds the point limit.");
        IReadOnlyList<OfficePoint> points;
        bool closed = shape.Kind != OfficeShapeKind.Line;
        switch (shape.Kind) {
            case OfficeShapeKind.Line:
            case OfficeShapeKind.Polygon: points = shape.Points; break;
            case OfficeShapeKind.Ellipse:
                points = OfficeCurveFlattening.Ellipse(shape.Width/2,shape.Height/2,shape.Width/2,shape.Height/2,pixelsPerUnit); break;
            case OfficeShapeKind.RoundedRectangle:
                points = OfficeCurveFlattening.RoundedRectangle(0,0,shape.Width,shape.Height,shape.CornerRadius,shape.CornerRadius,pixelsPerUnit); break;
            default: points = new[] {new OfficePoint(0,0),new OfficePoint(shape.Width,0),new OfficePoint(shape.Width,shape.Height),new OfficePoint(0,shape.Height)}; break;
        }
        if (points.Count > maximumPoints) throw new InvalidOperationException("Shape projection exceeds the point limit.");
        return new[] {new OfficeFlattenedPathContour(points,closed)};
    }

    internal static List<List<OfficePoint>> Create(IReadOnlyList<OfficeFlattenedPathContour> contours, double width,
        OfficeStrokeLineCap cap, OfficeStrokeLineJoin join, double miterLimit, IReadOnlyList<double>? dashPattern,
        double dashOffset, double pixelsPerUnit, double left, double top, double right, double bottom,
        CancellationToken cancellationToken = default, bool reset = false) =>
        Create(contours, width, cap, join, miterLimit, dashPattern, dashOffset, pixelsPerUnit,
            left, top, right, bottom, null, cancellationToken, reset);

    internal static List<List<OfficePoint>> Create(IReadOnlyList<OfficeFlattenedPathContour> contours, double width,
        OfficeStrokeLineCap cap, OfficeStrokeLineJoin join, double miterLimit, IReadOnlyList<double>? dashPattern,
        double dashOffset, double pixelsPerUnit, double left, double top, double right, double bottom,
        Action<int>? chargePoints, CancellationToken cancellationToken = default, bool reset = false) {
        var outlines = new List<List<OfficePoint>>();
        if (!IsFinite(width) || width <= 0) return outlines;
        if (!IsFinite(miterLimit) || miterLimit < 1) miterLimit = 4;
        if (!IsFinite(pixelsPerUnit) || pixelsPerUnit <= 0) pixelsPerUnit = 1;
        if (chargePoints == null) {
            // Direct raster and gradient painters need admission too. A supplied
            // operation budget can impose a tighter, shared projection limit.
            int remainingPoints = 2_000_000;
            chargePoints = points => {
                if (points < 0 || points > remainingPoints)
                    throw new NotSupportedException("Stroke projection exceeds the point limit.");
                remainingPoints -= points;
            };
        }
        chargePoints?.Invoke(dashPattern?.Count ?? 0);
        if (dashPattern != null && (dashPattern.Count & 1) != 0) chargePoints?.Invoke(dashPattern.Count);
        IReadOnlyList<double> pattern = NormalizeRasterDashPattern(NormalizeDashPattern(dashPattern), .25 / pixelsPerUnit);
        double cycle = 0;
        foreach (double length in pattern) cycle = cycle > double.MaxValue - length ? double.MaxValue : cycle + length;
        foreach (OfficeFlattenedPathContour contour in contours) {
            cancellationToken.ThrowIfCancellationRequested();
            chargePoints?.Invoke(contour.Points.Count);
            List<OfficePoint> points = OfficeContourPool.Rent(contour.Points.Count + 1);
            points.AddRange(contour.Points);
            if (contour.Closed && points.Count > 1 && !SameStrokePoint(points[0], points[points.Count - 1])) {
                chargePoints?.Invoke(1); points.Add(points[0]);
            }
            foreach (List<OfficePoint> run in CollectStrokeRuns(points, width, miterLimit, pattern, cycle, dashOffset, reset, left, top, right, bottom, cancellationToken,
                chargePoints: chargePoints)) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeRasterStroker.AppendOutline(run, width, cap, join, miterLimit, pixelsPerUnit, outlines, chargePoints, cancellationToken);
                OfficeContourPool.Release(run);
            }
            OfficeContourPool.Release(points);
        }
        return outlines;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
    private static double Distance(double x1, double y1, double x2, double y2) => Math.Sqrt((x2-x1)*(x2-x1)+(y2-y1)*(y2-y1));

    private static bool TryClipStrokeLine(ref OfficePoint start, ref OfficePoint end, double width, double length,
        double left, double top, double right, double bottom, out double leading, out double trailing) {
        leading = trailing = 0;
        double dx = end.X-start.X, dy = end.Y-start.Y, first = 0, last = 1;
        double padding = Math.Max(1, width / 2 + 1);
        if (!Clip(-dx, start.X-left+padding, ref first, ref last) || !Clip(dx, right-start.X+padding, ref first, ref last)
            || !Clip(-dy, start.Y-top+padding, ref first, ref last) || !Clip(dy, bottom-start.Y+padding, ref first, ref last)) return false;
        OfficePoint original = start;
        if (first != 0D) start = new OfficePoint(original.X+dx*first,original.Y+dy*first);
        if (last != 1D) end = new OfficePoint(original.X+dx*last,original.Y+dy*last);
        leading = length * first; trailing = length * (1-last);
        return true;
    }

    private static bool Clip(double direction, double distance, ref double first, ref double last) {
        if (direction == 0) return distance >= 0;
        double fraction = distance / direction;
        if (direction < 0) { if (fraction > last) return false; first = Math.Max(first,fraction); }
        else { if (fraction < first) return false; last = Math.Min(last,fraction); }
        return true;
    }
    private static List<List<OfficePoint>> CollectStrokeRuns(IReadOnlyList<OfficePoint> points, double width,
        double miterLimit, IReadOnlyList<double> pattern, double cycle, double offset, bool reset, double left, double top, double right, double bottom, System.Threading.CancellationToken cancellationToken,
        Dictionary<List<OfficePoint>, OfficePoint>? dotDirections = null, bool preserveVertices = false, bool? closed = null, HashSet<List<OfficePoint>>? closedRuns = null,
        Action<int>? chargePoints = null) {
        // An unbroken line is one run with every point. Later runs start small: a line that keeps leaving the canvas
        // has about as many runs as points.
        var runs = new List<List<OfficePoint>>();
        List<OfficePoint>? run = null;
        if (points.Count == 1) { chargePoints?.Invoke(1); runs.Add(new List<OfficePoint>(points)); return runs; }
        double phase = AdvancePatternPosition(0D, offset, cycle);
        bool complete = true;
        OfficePoint? pendingDegenerate = null;
        int pieces = 0;
        for (int i = 1; i < points.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (reset) { phase = AdvancePatternPosition(0D, offset, cycle); run = null; }
            OfficePoint start = points[i - 1], end = points[i];
            double length = Distance(start.X, start.Y, end.X, end.Y);
            if (!IsFinite(length)) { run = null; complete = false; continue; }
            if (preserveVertices ? length == 0D : length <= 1E-9D) {
                if (cycle <= 0D) AppendStrokeRun(runs, ref run, start, end, preserveVertices, chargePoints, runs.Count == 0 ? points.Count : 2);
                else if (preserveVertices && TouchesPaintedDash(phase, pattern, cycle)) {
                    if (run != null) AppendStrokeRun(runs, ref run, start, end, true, chargePoints);
                    else pendingDegenerate = start;
                }
                continue;
            }
            // Clip before subdividing dashes, preserving the phase of the invisible length.
            double paddingWidth = width * Math.Max(1D, miterLimit);
            if (!TryClipStrokeLine(ref start, ref end, paddingWidth, length, left, top, right, bottom, out double leading, out double trailing)) {
                phase = AdvancePatternPosition(phase, length, cycle); run = null; pendingDegenerate = null; complete = false; continue;
            }
            if (leading > 0D) { run = null; pendingDegenerate = null; complete = false; }
            phase = AdvancePatternPosition(phase, leading, cycle);
            double visibleLength = Distance(start.X, start.Y, end.X, end.Y);
            if (cycle <= 0D) {
                AppendStrokeRun(runs, ref run, start, end, preserveVertices, chargePoints, runs.Count == 0 ? points.Count : 2);
            } else {
                double position = 0D, patternOffset = phase;
                int index = 0;
                while (index < pattern.Count - 1 && patternOffset > 0D && patternOffset >= pattern[index]) { patternOffset -= pattern[index++]; }
                while (position < visibleLength) {
                    if (++pieces > 100000) throw new InvalidOperationException("The visible stroke exceeds the dash-piece limit.");
                    cancellationToken.ThrowIfCancellationRequested();
                    double remaining = pattern[index] - patternOffset;
                    if (remaining <= 0D) {
                        if (pattern[index] == 0D && (index & 1) == 0) {
                            var dot = new OfficePoint(start.X + (end.X - start.X) * (position / visibleLength), start.Y + (end.Y - start.Y) * (position / visibleLength));
                            chargePoints?.Invoke(1);
                            var dotRun = new List<OfficePoint> { dot }; runs.Add(dotRun);
                            if (dotDirections != null) dotDirections[dotRun] = new OfficePoint((end.X - start.X) / visibleLength, (end.Y - start.Y) / visibleLength);
                        }
                        index = (index + 1) % pattern.Count; patternOffset = 0D;
                        continue;
                    }
                    double next = Math.Min(visibleLength, position + remaining);
                    if (next <= position) {
                        phase = AdvancePatternPosition(phase, remaining, cycle);
                        index = (index + 1) % pattern.Count; patternOffset = 0D;
                        continue;
                    }
                    if ((index & 1) == 0) {
                        var a = position == 0D ? start : new OfficePoint(start.X + (end.X - start.X) * (position / visibleLength), start.Y + (end.Y - start.Y) * (position / visibleLength));
                        var b = next == visibleLength ? end : new OfficePoint(start.X + (end.X - start.X) * (next / visibleLength), start.Y + (end.Y - start.Y) * (next / visibleLength));
                        bool startsRun = run == null;
                        AppendStrokeRun(runs, ref run, a, b, preserveVertices, chargePoints);
                        // Carry join metadata into a painted segment, without creating
                        // a zero-only run that would independently paint horizontal caps.
                        if (startsRun && pendingDegenerate.HasValue && pendingDegenerate.Value.Equals(a)) {
                            chargePoints?.Invoke(1); run!.Insert(1, a);
                        }
                        pendingDegenerate = null;
                    } else { run = null; pendingDegenerate = null; complete = false; }
                    phase = AdvancePatternPosition(phase, next - position, cycle);
                    if (next - position >= remaining) { index = (index + 1) % pattern.Count; patternOffset = 0D; }
                    else patternOffset += next - position;
                    position = next;
                }
            }
            phase = AdvancePatternPosition(phase, trailing, cycle);
            if (trailing > 0D) { run = null; pendingDegenerate = null; complete = false; }
        }
        // A painted seam on a closed path is a join, not two caps.
        if (!reset && runs.Count > 1 && points.Count > 2 && (closed ?? SameStrokePoint(points[0], points[points.Count - 1]))) {
            List<OfficePoint> last = runs[runs.Count - 1], first = runs[0];
            if (preserveVertices ? last[last.Count - 1].Equals(first[0]) : SameStrokePoint(last[last.Count - 1], first[0])) {
                chargePoints?.Invoke(first.Count - 1);
                last.AddRange(first.GetRange(1, first.Count - 1)); runs.RemoveAt(0);
            }
        }
        if (closed == true && complete && runs.Count == 1) closedRuns?.Add(runs[0]);
        return runs;
    }

    private static void AppendStrokeRun(List<List<OfficePoint>> runs, ref List<OfficePoint>? run, OfficePoint start, OfficePoint end, bool exact = false,
        Action<int>? chargePoints = null, int expectedPoints = 2) {
        bool startsRun = run == null || !(exact ? run[run.Count - 1].Equals(start) : SameStrokePoint(run[run.Count - 1], start));
        chargePoints?.Invoke(startsRun ? 2 : 1);
        if (startsRun) { run = OfficeContourPool.Rent(expectedPoints); run.Add(start); runs.Add(run); }
        run!.Add(end);
    }

    private static bool SameStrokePoint(OfficePoint a, OfficePoint b) => Math.Abs(a.X - b.X) <= 1E-7D && Math.Abs(a.Y - b.Y) <= 1E-7D;
    private static List<double> NormalizeDashPattern(IReadOnlyList<double>? dashPattern) {
        List<double> pattern = new();
        if (dashPattern == null) {
            return pattern;
        }

        for (int i = 0; i < dashPattern.Count; i++) {
            double value = dashPattern[i];
            if (!IsFinite(value) || value < 0D) return new List<double>();
            pattern.Add(value);
        }

        if (!pattern.Exists(value => value > 0D)) return new List<double>();
        if ((pattern.Count & 1) == 1) {
            int originalCount = pattern.Count;
            for (int index = 0; index < originalCount; index++) pattern.Add(pattern[index]);
        }

        return pattern;
    }
    private static IReadOnlyList<double> NormalizeRasterDashPattern(IReadOnlyList<double> pattern, double minimum) {
        double smallest = double.MaxValue;
        for (int index = 0; index < pattern.Count; index++) {
            double length = pattern[index];
            if (IsFinite(length) && length > 0D) smallest = Math.Min(smallest, length);
        }
        if (smallest == double.MaxValue || smallest >= minimum) return pattern;

        double cycle = 0D;
        for (int index = 0; index < pattern.Count; index++) cycle += pattern[index];
        if (IsFinite(cycle) && cycle >= 4D * minimum * pattern.Count) {
            // Round or square caps turn a dash without length into a dot, so only that dash grows, not the gaps around it.
            var raised = new double[pattern.Count];
            for (int index = 0; index < pattern.Count; index++) raised[index] = pattern[index] > 0D ? Math.Max(pattern[index], minimum) : pattern[index];
            return raised;
        }

        double scale = minimum / smallest;
        var normalized = new double[pattern.Count];
        for (int index = 0; index < pattern.Count; index++) {
            normalized[index] = pattern[index] * scale;
            if (!IsFinite(scale) || !IsFinite(normalized[index])) {
                for (int fallbackIndex = 0; fallbackIndex < pattern.Count; fallbackIndex++) {
                    normalized[fallbackIndex] = Math.Max(pattern[fallbackIndex], minimum);
                }
                break;
            }
        }
        return normalized;
    }
    private static double AdvancePatternPosition(double patternPosition, double distance, double cycle) {
        if (!IsFinite(cycle) || cycle <= 0D) return 0D;
        double normalizedPosition = IsFinite(patternPosition) ? patternPosition % cycle : 0D;
        double normalizedDistance = IsFinite(distance) ? distance % cycle : 0D;
        double distanceUntilWrap = cycle - normalizedPosition;
        double advanced = normalizedDistance >= distanceUntilWrap
            ? normalizedDistance - distanceUntilWrap
            : normalizedPosition + normalizedDistance;
        return advanced < 0D ? advanced + cycle : advanced;
    }
}
