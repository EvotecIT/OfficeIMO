using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal readonly partial struct PdfPageClipPath : IEquatable<PdfPageClipPath> {
    internal const int MaximumPendingTextClippingPaths = 4096;
    internal const long MaximumClippingIntersectionWork = 1_000_000L;
    internal const long MaximumTextClippingIntersectionWork = MaximumClippingIntersectionWork;
    private const int CurveFlatteningPointCount = 24;
    // The parser copies the active clip with every saved state and text run, so the fields live in one shared
    // immutable object. A default clip has none and reads as an empty path.
    private readonly State? _state;

    private bool _canServeAsExactPathClip => _state?.CanServeAsExactPathClip ?? false;
    private bool _isPrimaryExact => _state?.IsPrimaryExact ?? false;
    private bool _rectangularPrimary => _state?.RectangularPrimary ?? false;
    private IntersectionChain? _renderingIntersections => _state?.RenderingIntersections;

    private sealed class State {
        internal State(double x, double y, double width, double height, bool isRectangle, OfficeFillRule fillRule,
            IReadOnlyList<OfficePathCommand> commands, bool isPrimaryExact, bool containsTextClipping,
            bool canServeAsExactPathClip, IntersectionChain? renderingIntersections, bool rectangularPrimary) {
            X = x;
            Y = y;
            Width = width;
            Height = height;
            IsRectangle = isRectangle;
            FillRule = fillRule;
            Commands = commands;
            IsPrimaryExact = isPrimaryExact;
            ContainsTextClipping = containsTextClipping;
            CanServeAsExactPathClip = canServeAsExactPathClip;
            RenderingIntersections = renderingIntersections;
            RectangularPrimary = rectangularPrimary;
        }

        internal readonly double X, Y, Width, Height;
        internal readonly bool IsRectangle, IsPrimaryExact, ContainsTextClipping, CanServeAsExactPathClip;
        // Set when a rectangular primary is stored as a path so rectangle shortcuts cannot ignore the intersections.
        internal readonly bool RectangularPrimary;
        internal readonly OfficeFillRule FillRule;
        internal readonly IReadOnlyList<OfficePathCommand> Commands;
        // Absolute page-space paths, without intersections of their own, that renderers also clip by; usually null.
        internal readonly IntersectionChain? RenderingIntersections;
    }

    /// <summary>Whether both clips have the same area and share their path. Paint states with equal clips share cached forms.</summary>
    public bool Equals(PdfPageClipPath other) =>
        ReferenceEquals(_state, other._state) ||
        _state is State left && other._state is State right &&
        left.X.Equals(right.X) && left.Y.Equals(right.Y) && left.Width.Equals(right.Width) && left.Height.Equals(right.Height) &&
        left.IsRectangle == right.IsRectangle && left.FillRule == right.FillRule &&
        ReferenceEquals(left.Commands, right.Commands) &&
        left.IsPrimaryExact == right.IsPrimaryExact && left.ContainsTextClipping == right.ContainsTextClipping &&
        left.CanServeAsExactPathClip == right.CanServeAsExactPathClip &&
        ReferenceEquals(left.RenderingIntersections, right.RenderingIntersections) &&
        left.RectangularPrimary == right.RectangularPrimary;

    public override bool Equals(object? obj) => obj is PdfPageClipPath other && Equals(other);

    public override int GetHashCode() => _state is State state
        ? unchecked((((state.X.GetHashCode() * 31) + state.Y.GetHashCode()) * 31 + state.Width.GetHashCode()) * 31 + state.Height.GetHashCode())
        : 0;

    private PdfPageClipPath(
        double x,
        double y,
        double width,
        double height,
        bool isRectangle,
        OfficeFillRule fillRule,
        IReadOnlyList<OfficePathCommand> commands,
        bool isExact = true,
        bool containsTextClipping = false,
        bool? canServeAsExactPathClip = null,
        IntersectionChain? renderingIntersections = null,
        bool rectangularPrimary = false) {
        _state = new State(x, y, width, height, isRectangle, fillRule, commands, isExact, containsTextClipping,
            canServeAsExactPathClip ?? ComputeCanServeAsExactPathClip(isRectangle, isExact, commands),
            renderingIntersections, rectangularPrimary);
    }

    public static PdfPageClipPath Rectangle(double x, double y, double width, double height) =>
        new PdfPageClipPath(x, y, width, height, true, OfficeFillRule.EvenOdd, Array.Empty<OfficePathCommand>());

    public static PdfPageClipPath ResolveActiveClip(PdfPageClipPath? activeClipPath, PdfPageClipPath clipPath) =>
        ResolveActiveClip(activeClipPath, clipPath, textClippingBudget: null);

    internal static PdfPageClipPath ResolveActiveClip(
        PdfPageClipPath? activeClipPath,
        PdfPageClipPath clipPath,
        PdfTextClippingBudget? textClippingBudget) {
        if (!activeClipPath.HasValue) {
            return clipPath;
        }

        // Geometry is resolved on the primary paths; rendering intersections of both sides carry over unchanged.
        PdfPageClipPath activeClip = activeClipPath.Value;
        PdfPageClipPath resolvedClip = ResolvePrimaryClip(
            activeClip.WithoutRenderingIntersections(),
            clipPath.WithoutRenderingIntersections(),
            textClippingBudget,
            out PdfPageClipPath[]? renderingIntersections);
        return resolvedClip.WithRenderingIntersections(CombineRenderingIntersections(
            activeClip._renderingIntersections,
            clipPath._renderingIntersections,
            renderingIntersections,
            textClippingBudget));
    }

    private static PdfPageClipPath ResolvePrimaryClip(
        PdfPageClipPath active,
        PdfPageClipPath clipPath,
        PdfTextClippingBudget? textClippingBudget,
        out PdfPageClipPath[]? renderingIntersections) {
        renderingIntersections = null;
        bool containsTextClipping = active.ContainsTextClipping || clipPath.ContainsTextClipping;
        if (!active.IsRectangle || !clipPath.IsRectangle) {
            if (active.IsRectangle) {
                PdfPageClipPath resolved = IntersectClipBounds(active, clipPath, out PdfPageClipPath intersection)
                    ? IntersectPathWithRectangle(clipPath, active, intersection, textClippingBudget)
                    : Rectangle(Math.Max(active.X, clipPath.X), Math.Max(active.Y, clipPath.Y), 0D, 0D);
                return resolved
                    .WithExactness(resolved.IsExact && active.IsExact && clipPath.IsExact)
                    .WithTextClipping(containsTextClipping);
            }

            if (clipPath.IsRectangle) {
                PdfPageClipPath resolved = IntersectClipBounds(active, clipPath, out PdfPageClipPath intersection)
                    ? IntersectPathWithRectangle(active, clipPath, intersection, textClippingBudget)
                    : Rectangle(Math.Max(active.X, clipPath.X), Math.Max(active.Y, clipPath.Y), 0D, 0D);
                return resolved
                    .WithExactness(resolved.IsExact && active.IsExact && clipPath.IsExact)
                    .WithTextClipping(containsTextClipping);
            }

            if (!IntersectClipBounds(active, clipPath, out PdfPageClipPath pathIntersection)) {
                return Rectangle(Math.Max(active.X, clipPath.X), Math.Max(active.Y, clipPath.Y), 0D, 0D)
                    .WithExactness(active.IsExact && clipPath.IsExact)
                    .WithTextClipping(containsTextClipping);
            }

            PdfPageClipPath pathResult = CanServeAsExactPathClip(clipPath) || !CanServeAsExactPathClip(active)
                ? IntersectPathWithPath(active, clipPath, pathIntersection, textClippingBudget, out renderingIntersections)
                : IntersectPathWithPath(clipPath, active, pathIntersection, textClippingBudget, out renderingIntersections);
            return pathResult
                .WithExactness(pathResult.IsExact && active.IsExact && clipPath.IsExact)
                .WithTextClipping(containsTextClipping);
        }

        PdfPageClipPath rectangleResult = IntersectClipBounds(active, clipPath, out PdfPageClipPath rectangleIntersection)
            ? rectangleIntersection
            : Rectangle(Math.Max(active.X, clipPath.X), Math.Max(active.Y, clipPath.Y), 0D, 0D);
        return rectangleResult
            .WithExactness(active.IsExact && clipPath.IsExact)
            .WithTextClipping(containsTextClipping);
    }

    public static bool TryCombineTextClippingPaths(IReadOnlyList<PdfPageClipPath> paths, out PdfPageClipPath clipPath) {
        clipPath = default;
        if (paths.Count == 0) return false;
        ThrowIfTextClippingPathBudgetExceeded(paths.Count - 1);
        if (paths.Count == 1) {
            clipPath = paths[0].WithTextClipping(true);
            return true;
        }

        var commands = new List<OfficePathCommand>(checked(paths.Count * 5));
        bool dropsRenderingIntersections = false;
        for (int i = 0; i < paths.Count; i++) {
            PdfPageClipPath path = paths[i];
            dropsRenderingIntersections |= path._renderingIntersections != null;
            if (!path.IsRectangle) {
                commands.AddRange(path.Commands);
                continue;
            }

            double right = path.X + path.Width;
            double bottom = path.Y + path.Height;
            commands.Add(OfficePathCommand.MoveTo(new OfficePoint(path.X, path.Y)));
            commands.Add(OfficePathCommand.LineTo(new OfficePoint(right, path.Y)));
            commands.Add(OfficePathCommand.LineTo(new OfficePoint(right, bottom)));
            commands.Add(OfficePathCommand.LineTo(new OfficePoint(path.X, bottom)));
            commands.Add(OfficePathCommand.Close());
        }

        if (!TryCreatePath(commands, OfficeFillRule.NonZero, out clipPath)) {
            return false;
        }

        // A union of primary paths is a superset of the union of their rendered intersections.
        if (dropsRenderingIntersections) clipPath = clipPath.WithExactness(false);
        clipPath = clipPath.WithTextClipping(true);
        return true;
    }

    internal static void ThrowIfTextClippingPathBudgetExceeded(int currentCount) {
        if (currentCount >= MaximumPendingTextClippingPaths) {
            throw PdfReadLimit.Exceeded(
                "TextClippingPaths",
                MaximumPendingTextClippingPaths,
                (long)currentCount + 1L);
        }
    }

    private static bool IntersectClipBounds(PdfPageClipPath first, PdfPageClipPath second, out PdfPageClipPath intersection) {
        double left = Math.Max(first.X, second.X);
        double top = Math.Max(first.Y, second.Y);
        double right = Math.Min(first.X + first.Width, second.X + second.Width);
        double bottom = Math.Min(first.Y + first.Height, second.Y + second.Height);
        double width = right - left;
        double height = bottom - top;
        if (width <= 0D || height <= 0D) {
            intersection = default;
            return false;
        }

        intersection = Rectangle(left, top, width, height);
        return true;
    }

    private static PdfPageClipPath IntersectPathWithRectangle(
        PdfPageClipPath pathClip,
        PdfPageClipPath rectangleClip,
        PdfPageClipPath intersection,
        PdfTextClippingBudget? textClippingBudget) {
        // A rectangle that encloses the path's control-point bounds removes nothing, so the path is the exact intersection.
        if (rectangleClip.X <= pathClip.X && rectangleClip.Y <= pathClip.Y &&
            pathClip.X + pathClip.Width <= rectangleClip.X + rectangleClip.Width &&
            pathClip.Y + pathClip.Height <= rectangleClip.Y + rectangleClip.Height) {
            return pathClip;
        }

        textClippingBudget?.ChargeLinearIntersectionWork(pathClip.Commands.Count);
        textClippingBudget?.ChargeLinearIntersectionWork(CountFlattenedPathVertices(pathClip.Commands));
        List<OfficePathCommand> clippedCommands = ClipPathCommandsToRectangle(pathClip.Commands, rectangleClip, textClippingBudget);
        PdfPageClipPath result = clippedCommands.Count > 0 && TryCreatePath(clippedCommands, pathClip.FillRule, out PdfPageClipPath clippedPath)
            ? clippedPath
            : Rectangle(intersection.X, intersection.Y, 0D, 0D);
        return result.WithExactness(pathClip.IsExact &&
            !ContainsCurve(pathClip.Commands) &&
            HasRepresentableClippedContours(pathClip, result, textClippingBudget));
    }

    private static PdfPageClipPath IntersectPathWithPath(
        PdfPageClipPath active,
        PdfPageClipPath next,
        PdfPageClipPath intersection,
        PdfTextClippingBudget? textClippingBudget,
        out PdfPageClipPath[]? renderingIntersections) {
        renderingIntersections = null;
        textClippingBudget?.ChargeFlattenedPathWork(active.Commands, next.Commands);
        bool isExact = active.IsExact && next.IsExact &&
            !ContainsCurve(active.Commands) &&
            !ContainsCurve(next.Commands);
        List<List<OfficePoint>> subjectContours = FlattenPathContours(active.Commands);
        List<List<OfficePoint>> clipContours = FlattenPathContours(next.Commands);
        if (subjectContours.Count == 0 || clipContours.Count == 0) {
            return Rectangle(intersection.X, intersection.Y, 0D, 0D).WithExactness(isExact);
        }

        var intersectedContours = new List<List<OfficePoint>>();
        bool canClipPerContour = AreAllConvexContours(clipContours, textClippingBudget)
            && !HasOverlappingContourBounds(clipContours, textClippingBudget);
        if (!canClipPerContour) {
            // Exact arbitrary path intersection needs a general polygon boolean engine.
            // The bounds stay a conservative superset for geometry consumers, so unsupported
            // clip complexity cannot suppress visible-content reporting or discard the element;
            // renderers intersect both exact paths, each with its own fill rule, by coverage.
            renderingIntersections = new[] { active, next };
            return intersection.WithExactness(active.IsExact && next.IsExact);
        }

        for (int i = 0; i < subjectContours.Count; i++) {
            for (int clipIndex = 0; clipIndex < clipContours.Count; clipIndex++) {
                List<OfficePoint> clipped = ClipPolygonToConvexPolygon(
                    subjectContours[i],
                    clipContours[clipIndex],
                    textClippingBudget);
                if (clipped.Count >= 3) {
                    intersectedContours.Add(clipped);
                }
            }
        }

        List<OfficePathCommand> commands = BuildClosedContourCommands(intersectedContours);
        PdfPageClipPath result = commands.Count > 0 && TryCreatePath(commands, active.FillRule, out PdfPageClipPath path)
            ? path
            : Rectangle(intersection.X, intersection.Y, 0D, 0D);
        return result.WithExactness(isExact && HasRepresentableClippedContours(active, result, textClippingBudget));
    }

    private static bool CanServeAsExactPathClip(PdfPageClipPath path) => path._canServeAsExactPathClip;

    private static bool ComputeCanServeAsExactPathClip(
        bool isRectangle,
        bool isExact,
        IReadOnlyList<OfficePathCommand> commands) {
        if (isRectangle) return true;
        if (!isExact || ContainsCurve(commands)) return false;
        List<List<OfficePoint>> contours = FlattenPathContours(commands);
        return contours.Count > 0 && AreAllConvexContours(contours, textClippingBudget: null) &&
            !HasOverlappingContourBounds(contours, textClippingBudget: null);
    }

    private static bool ContainsCurve(IReadOnlyList<OfficePathCommand> commands) {
        for (int i = 0; i < commands.Count; i++) {
            if (commands[i].Kind == OfficePathCommandKind.QuadraticBezierTo ||
                commands[i].Kind == OfficePathCommandKind.CubicBezierTo) return true;
        }
        return false;
    }

    private static bool HasRepresentableClippedContours(
        PdfPageClipPath source,
        PdfPageClipPath clipped,
        PdfTextClippingBudget? textClippingBudget = null) {
        if ((clipped.IsRectangle && clipped.Width <= 0D) || clipped.Height <= 0D) return true;
        List<List<OfficePoint>> sourceContours = FlattenPathContours(source.Commands);
        List<List<OfficePoint>> clippedContours = clipped.IsRectangle
            ? new List<List<OfficePoint>> {
                new List<OfficePoint> {
                    new OfficePoint(clipped.X, clipped.Y),
                    new OfficePoint(clipped.X + clipped.Width, clipped.Y),
                    new OfficePoint(clipped.X + clipped.Width, clipped.Y + clipped.Height),
                    new OfficePoint(clipped.X, clipped.Y + clipped.Height)
                }
            }
            : FlattenPathContours(clipped.Commands);
        if (sourceContours.Count == 0 || clippedContours.Count == 0) return false;
        // Clipping keeps unclipped source edges exactly; only edges the clip introduced need the containment test.
        var sourceEdges = new HashSet<(OfficePoint Start, OfficePoint End)>();
        for (int contourIndex = 0; contourIndex < sourceContours.Count; contourIndex++) {
            List<OfficePoint> contour = sourceContours[contourIndex];
            for (int pointIndex = 0; pointIndex < contour.Count; pointIndex++) {
                sourceEdges.Add((contour[pointIndex], contour[(pointIndex + 1) % contour.Count]));
            }
        }
        for (int contourIndex = 0; contourIndex < clippedContours.Count; contourIndex++) {
            List<OfficePoint> contour = clippedContours[contourIndex];
            for (int pointIndex = 0; pointIndex < contour.Count; pointIndex++) {
                OfficePoint start = contour[pointIndex];
                OfficePoint end = contour[(pointIndex + 1) % contour.Count];
                if (sourceEdges.Contains((start, end))) continue;
                if (!IsSegmentWithinFilledArea(sourceContours, source.FillRule, start, end, textClippingBudget)) return false;
            }
        }
        return true;
    }

    private static bool ContainsFilledPoint(
        List<List<OfficePoint>> contours,
        OfficeFillRule fillRule,
        OfficePoint point,
        PdfTextClippingBudget? textClippingBudget = null,
        PdfReadPage.VisualGeometryBudget? geometryBudget = null) {
        textClippingBudget?.ChargeContourIntersectionWork(contours);
        int winding = 0;
        bool inside = false;
        for (int contourIndex = 0; contourIndex < contours.Count; contourIndex++) {
            List<OfficePoint> contour = contours[contourIndex];
            for (int pointIndex = 0; pointIndex < contour.Count; pointIndex++) {
                if (geometryBudget != null && !geometryBudget.TryUseOperation()) return true;
                OfficePoint start = contour[pointIndex];
                OfficePoint end = contour[(pointIndex + 1) % contour.Count];
                if (IsPointOnSegment(point, start, end)) return true;
                bool crosses = start.Y <= point.Y ? end.Y > point.Y : end.Y <= point.Y;
                if (!crosses) continue;
                double cross = ((end.X - start.X) * (point.Y - start.Y)) - ((point.X - start.X) * (end.Y - start.Y));
                if (fillRule == OfficeFillRule.EvenOdd) {
                    if ((end.Y > start.Y && cross > 0D) || (end.Y < start.Y && cross < 0D)) inside = !inside;
                } else if (end.Y > start.Y && cross > 0D) {
                    winding++;
                } else if (end.Y < start.Y && cross < 0D) {
                    winding--;
                }
            }
        }
        return fillRule == OfficeFillRule.EvenOdd ? inside : winding != 0;
    }

    private static bool IsPointOnSegment(OfficePoint point, OfficePoint start, OfficePoint end) {
        double cross = ((end.X - start.X) * (point.Y - start.Y)) - ((end.Y - start.Y) * (point.X - start.X));
        if (Math.Abs(cross) > 0.001D) return false;
        return point.X >= Math.Min(start.X, end.X) - 0.001D &&
            point.X <= Math.Max(start.X, end.X) + 0.001D &&
            point.Y >= Math.Min(start.Y, end.Y) - 0.001D &&
            point.Y <= Math.Max(start.Y, end.Y) + 0.001D;
    }

    private static bool AreAllConvexContours(
        List<List<OfficePoint>> contours,
        PdfTextClippingBudget? textClippingBudget) {
        for (int index = 0; index < contours.Count; index++) {
            bool isConvex = IsConvexContour(contours[index], out int inspectedEdges);
            textClippingBudget?.ChargeLinearIntersectionWork(inspectedEdges);
            if (!isConvex) return false;
        }
        return true;
    }

    private static bool IsConvexContour(List<OfficePoint> contour) =>
        IsConvexContour(contour, out _);

    private static bool IsConvexContour(List<OfficePoint> contour, out int inspectedEdges) {
        inspectedEdges = 0;
        if (contour.Count < 3) {
            return false;
        }

        double sign = 0D;
        // Every turn of a star polygon has one sign too, but its outline goes around more than once: a convex one
        // changes its horizontal direction exactly twice.
        double firstDirection = 0D, direction = 0D;
        int directionChanges = 0;
        for (int i = 0; i < contour.Count; i++) {
            inspectedEdges++;
            OfficePoint a = contour[i];
            OfficePoint b = contour[(i + 1) % contour.Count];
            OfficePoint c = contour[(i + 2) % contour.Count];
            double edgeDirection = Math.Sign(b.X - a.X);
            if (edgeDirection != 0D) {
                if (direction == 0D) firstDirection = edgeDirection;
                else if (edgeDirection != direction && ++directionChanges > 2) return false;
                direction = edgeDirection;
            }
            double cross = ((b.X - a.X) * (c.Y - b.Y)) - ((b.Y - a.Y) * (c.X - b.X));
            if (cross == 0D) {
                continue;
            }

            double currentSign = Math.Sign(cross);
            if (sign == 0D) {
                sign = currentSign;
            } else if (Math.Sign(sign) != Math.Sign(currentSign)) {
                return false;
            }
        }

        if (direction != firstDirection) directionChanges++;
        return sign != 0D && directionChanges <= 2;
    }

    private static bool HasOverlappingContourBounds(
        List<List<OfficePoint>> contours,
        PdfTextClippingBudget? textClippingBudget) {
        var bounds = new (double Left, double Top, double Right, double Bottom)[contours.Count];
        for (int i = 0; i < contours.Count; i++) {
            GetContourBounds(contours[i], out double left, out double top, out double right, out double bottom);
            bounds[i] = (left, top, right, bottom);
        }
        textClippingBudget?.ChargeContourBoundsWork(contours);

        long pendingChecks = 0L;
        for (int i = 0; i < bounds.Length; i++) {
            (double left, double top, double right, double bottom) = bounds[i];
            for (int j = i + 1; j < contours.Count; j++) {
                (double otherLeft, double otherTop, double otherRight, double otherBottom) = bounds[j];
                pendingChecks++;
                if (left < otherRight && right > otherLeft && top < otherBottom && bottom > otherTop) {
                    textClippingBudget?.ChargeLinearIntersectionWork(pendingChecks);
                    return true;
                }
                if (pendingChecks == 1024L) {
                    textClippingBudget?.ChargeLinearIntersectionWork(pendingChecks);
                    pendingChecks = 0L;
                }
            }
        }
        textClippingBudget?.ChargeLinearIntersectionWork(pendingChecks);

        return false;
    }

    private static void GetContourBounds(List<OfficePoint> contour, out double left, out double top, out double right, out double bottom) {
        left = right = contour[0].X;
        top = bottom = contour[0].Y;
        for (int i = 1; i < contour.Count; i++) {
            OfficePoint point = contour[i];
            left = Math.Min(left, point.X);
            top = Math.Min(top, point.Y);
            right = Math.Max(right, point.X);
            bottom = Math.Max(bottom, point.Y);
        }
    }

    private static List<List<OfficePoint>> FlattenPathContours(IReadOnlyList<OfficePathCommand> commands) {
        var contours = new List<List<OfficePoint>>();
        List<OfficePoint>? current = null;
        OfficePoint currentPoint = default;
        bool hasCurrentPoint = false;
        for (int i = 0; i < commands.Count; i++) {
            OfficePathCommand command = commands[i];
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    AddFlattenedContour(contours, current);
                    currentPoint = command.Point;
                    current = new List<OfficePoint> { currentPoint };
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.LineTo:
                    EnsureContour(ref current, currentPoint, hasCurrentPoint);
                    currentPoint = command.Point;
                    current!.Add(currentPoint);
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.QuadraticBezierTo:
                    EnsureContour(ref current, currentPoint, hasCurrentPoint);
                    current!.AddRange(OfficeGeometry.CreateQuadraticBezierPoints(currentPoint, command.ControlPoint1, command.Point, CurveFlatteningPointCount));
                    currentPoint = command.Point;
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    EnsureContour(ref current, currentPoint, hasCurrentPoint);
                    current!.AddRange(OfficeGeometry.CreateCubicBezierPoints(currentPoint, command.ControlPoint1, command.ControlPoint2, command.Point, CurveFlatteningPointCount));
                    currentPoint = command.Point;
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.Close:
                    if (current != null && current.Count > 0) {
                        currentPoint = current[0];
                        hasCurrentPoint = true;
                    }
                    AddFlattenedContour(contours, current);
                    current = hasCurrentPoint
                        ? new List<OfficePoint> { currentPoint }
                        : null;
                    break;
            }
        }

        AddFlattenedContour(contours, current);
        return contours;
    }

    private static void AddFlattenedContour(List<List<OfficePoint>> contours, List<OfficePoint>? contour) {
        if (contour == null || contour.Count < 3) {
            return;
        }

        if (contour[0].X == contour[contour.Count - 1].X &&
            contour[0].Y == contour[contour.Count - 1].Y) {
            contour.RemoveAt(contour.Count - 1);
        }

        if (contour.Count >= 3) {
            contours.Add(contour);
        }
    }

    internal static List<OfficePoint> ClipPolygonToConvexPolygon(
        IReadOnlyList<OfficePoint> subject,
        List<OfficePoint> clip,
        PdfTextClippingBudget? textClippingBudget) {
        var output = new List<OfficePoint>(subject);
        if (clip.Count < 3) {
            output.Clear();
            return output;
        }

        textClippingBudget?.ChargeLinearIntersectionWork(clip.Count);
        bool positiveArea = SignedArea(clip) >= 0D;
        for (int i = 0; i < clip.Count && output.Count > 0; i++) {
            OfficePoint edgeStart = clip[i];
            OfficePoint edgeEnd = clip[(i + 1) % clip.Count];
            var input = output;
            textClippingBudget?.ChargeLinearIntersectionWork(input.Count);
            output = new List<OfficePoint>();
            OfficePoint previous = input[input.Count - 1];
            bool previousInside = IsInsideClipEdge(previous, edgeStart, edgeEnd, positiveArea);
            for (int j = 0; j < input.Count; j++) {
                OfficePoint current = input[j];
                bool currentInside = IsInsideClipEdge(current, edgeStart, edgeEnd, positiveArea);
                if (currentInside) {
                    if (!previousInside) {
                        output.Add(IntersectLines(previous, current, edgeStart, edgeEnd));
                    }

                    output.Add(current);
                } else if (previousInside) {
                    output.Add(IntersectLines(previous, current, edgeStart, edgeEnd));
                }

                previous = current;
                previousInside = currentInside;
            }
        }

        return output;
    }

    private static bool IsInsideClipEdge(OfficePoint point, OfficePoint edgeStart, OfficePoint edgeEnd, bool positiveArea) {
        double cross = ((edgeEnd.X - edgeStart.X) * (point.Y - edgeStart.Y)) -
            ((edgeEnd.Y - edgeStart.Y) * (point.X - edgeStart.X));
        return positiveArea ? cross >= 0D : cross <= 0D;
    }

    private static OfficePoint IntersectLines(OfficePoint firstStart, OfficePoint firstEnd, OfficePoint secondStart, OfficePoint secondEnd) {
        double x1 = firstStart.X;
        double y1 = firstStart.Y;
        double x2 = firstEnd.X;
        double y2 = firstEnd.Y;
        double x3 = secondStart.X;
        double y3 = secondStart.Y;
        double x4 = secondEnd.X;
        double y4 = secondEnd.Y;
        double denominator = ((x1 - x2) * (y3 - y4)) - ((y1 - y2) * (x3 - x4));
        if (denominator == 0D) {
            return firstEnd;
        }

        double px = ((((x1 * y2) - (y1 * x2)) * (x3 - x4)) - ((x1 - x2) * ((x3 * y4) - (y3 * x4)))) / denominator;
        double py = ((((x1 * y2) - (y1 * x2)) * (y3 - y4)) - ((y1 - y2) * ((x3 * y4) - (y3 * x4)))) / denominator;
        return new OfficePoint(px, py);
    }

    private static double SignedArea(List<OfficePoint> contour) {
        double area = 0D;
        for (int i = 0; i < contour.Count; i++) {
            OfficePoint current = contour[i];
            OfficePoint next = contour[(i + 1) % contour.Count];
            area += (current.X * next.Y) - (next.X * current.Y);
        }

        return area / 2D;
    }

    private static List<OfficePathCommand> BuildClosedContourCommands(List<List<OfficePoint>> contours) {
        var commands = new List<OfficePathCommand>();
        for (int i = 0; i < contours.Count; i++) {
            List<OfficePoint> contour = contours[i];
            if (contour.Count < 3) {
                continue;
            }

            commands.Add(OfficePathCommand.MoveTo(contour[0].X, contour[0].Y));
            for (int j = 1; j < contour.Count; j++) {
                if (contour[j].X != contour[j - 1].X || contour[j].Y != contour[j - 1].Y) {
                    commands.Add(OfficePathCommand.LineTo(contour[j].X, contour[j].Y));
                }
            }

            commands.Add(OfficePathCommand.Close());
        }

        return commands;
    }

    private static List<OfficePathCommand> ClipPathCommandsToRectangle(
        IReadOnlyList<OfficePathCommand> commands,
        PdfPageClipPath rectangle,
        PdfTextClippingBudget? textClippingBudget = null) {
        var clippedCommands = new List<OfficePathCommand>();
        List<OfficePoint>? current = null;
        OfficePoint currentPoint = default;
        bool hasCurrentPoint = false;
        for (int i = 0; i < commands.Count; i++) {
            OfficePathCommand command = commands[i];
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    AddClippedContour(clippedCommands, current, rectangle, textClippingBudget);
                    currentPoint = command.Point;
                    current = new List<OfficePoint> { currentPoint };
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.LineTo:
                    EnsureContour(ref current, currentPoint, hasCurrentPoint);
                    currentPoint = command.Point;
                    current!.Add(currentPoint);
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.QuadraticBezierTo:
                    EnsureContour(ref current, currentPoint, hasCurrentPoint);
                    current!.AddRange(OfficeGeometry.CreateQuadraticBezierPoints(currentPoint, command.ControlPoint1, command.Point, CurveFlatteningPointCount));
                    currentPoint = command.Point;
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    EnsureContour(ref current, currentPoint, hasCurrentPoint);
                    current!.AddRange(OfficeGeometry.CreateCubicBezierPoints(currentPoint, command.ControlPoint1, command.ControlPoint2, command.Point, CurveFlatteningPointCount));
                    currentPoint = command.Point;
                    hasCurrentPoint = true;
                    break;
                case OfficePathCommandKind.Close:
                    if (current != null && current.Count > 0) {
                        currentPoint = current[0];
                        hasCurrentPoint = true;
                    }
                    AddClippedContour(clippedCommands, current, rectangle, textClippingBudget);
                    current = hasCurrentPoint
                        ? new List<OfficePoint> { currentPoint }
                        : null;
                    break;
            }
        }

        AddClippedContour(clippedCommands, current, rectangle, textClippingBudget);
        return clippedCommands;
    }

    internal static long CountFlattenedPathVertices(IReadOnlyList<OfficePathCommand> commands) {
        long vertices = 0L;
        for (int index = 0; index < commands.Count; index++) {
            vertices += commands[index].Kind switch {
                OfficePathCommandKind.QuadraticBezierTo or OfficePathCommandKind.CubicBezierTo => CurveFlatteningPointCount,
                OfficePathCommandKind.MoveTo or OfficePathCommandKind.LineTo => 1L,
                _ => 0L
            };
        }
        return vertices;
    }

    private static void EnsureContour(ref List<OfficePoint>? current, OfficePoint currentPoint, bool hasCurrentPoint) {
        if (current == null) {
            current = hasCurrentPoint ? new List<OfficePoint> { currentPoint } : new List<OfficePoint>();
        }
    }

    private static void AddClippedContour(
        List<OfficePathCommand> commands,
        List<OfficePoint>? contour,
        PdfPageClipPath rectangle,
        PdfTextClippingBudget? textClippingBudget) {
        if (contour == null || contour.Count < 3) {
            return;
        }

        List<OfficePoint> clipped = ClipPolygonToRectangle(contour, rectangle, textClippingBudget);
        if (clipped.Count < 3) {
            return;
        }

        commands.Add(OfficePathCommand.MoveTo(clipped[0].X, clipped[0].Y));
        for (int i = 1; i < clipped.Count; i++) {
            if (clipped[i].X != clipped[i - 1].X || clipped[i].Y != clipped[i - 1].Y) {
                commands.Add(OfficePathCommand.LineTo(clipped[i].X, clipped[i].Y));
            }
        }

        commands.Add(OfficePathCommand.Close());
    }

    private static List<OfficePoint> ClipPolygonToRectangle(
        IReadOnlyList<OfficePoint> polygon,
        PdfPageClipPath rectangle,
        PdfTextClippingBudget? textClippingBudget) {
        List<OfficePoint> points = new(polygon);
        points = ClipPolygon(points, point => point.X >= rectangle.X, (from, to) => IntersectVertical(from, to, rectangle.X), textClippingBudget);
        points = ClipPolygon(points, point => point.X <= rectangle.X + rectangle.Width, (from, to) => IntersectVertical(from, to, rectangle.X + rectangle.Width), textClippingBudget);
        points = ClipPolygon(points, point => point.Y >= rectangle.Y, (from, to) => IntersectHorizontal(from, to, rectangle.Y), textClippingBudget);
        points = ClipPolygon(points, point => point.Y <= rectangle.Y + rectangle.Height, (from, to) => IntersectHorizontal(from, to, rectangle.Y + rectangle.Height), textClippingBudget);
        return points;
    }

    private static List<OfficePoint> ClipPolygon(
        List<OfficePoint> input,
        Func<OfficePoint, bool> inside,
        Func<OfficePoint, OfficePoint, OfficePoint> intersect,
        PdfTextClippingBudget? textClippingBudget) {
        var output = new List<OfficePoint>();
        if (input.Count == 0) {
            return output;
        }

        textClippingBudget?.ChargeLinearIntersectionWork(input.Count);

        OfficePoint previous = input[input.Count - 1];
        bool previousInside = inside(previous);
        for (int i = 0; i < input.Count; i++) {
            OfficePoint current = input[i];
            bool currentInside = inside(current);
            if (currentInside) {
                if (!previousInside) {
                    output.Add(intersect(previous, current));
                }

                output.Add(current);
            } else if (previousInside) {
                output.Add(intersect(previous, current));
            }

            previous = current;
            previousInside = currentInside;
        }

        return output;
    }

    private static OfficePoint IntersectVertical(OfficePoint from, OfficePoint to, double x) {
        double denominator = to.X - from.X;
        double t = denominator == 0D ? 0D : (x - from.X) / denominator;
        return new OfficePoint(x, from.Y + ((to.Y - from.Y) * t));
    }

    private static OfficePoint IntersectHorizontal(OfficePoint from, OfficePoint to, double y) {
        double denominator = to.Y - from.Y;
        double t = denominator == 0D ? 0D : (y - from.Y) / denominator;
        return new OfficePoint(from.X + ((to.X - from.X) * t), y);
    }

    public static bool TryCreatePath(IReadOnlyList<OfficePathCommand> commands, OfficeFillRule fillRule, out PdfPageClipPath clipPath) {
        clipPath = default;
        if (commands.Count == 0 || commands[0].Kind != OfficePathCommandKind.MoveTo) {
            return false;
        }

        bool hasPoint = false;
        bool hasDraw = false;
        double left = 0D;
        double top = 0D;
        double right = 0D;
        double bottom = 0D;
        for (int i = 0; i < commands.Count; i++) {
            OfficePathCommand command = commands[i];
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    Include(command.Point, ref hasPoint, ref left, ref top, ref right, ref bottom);
                    break;
                case OfficePathCommandKind.LineTo:
                    Include(command.Point, ref hasPoint, ref left, ref top, ref right, ref bottom);
                    hasDraw = true;
                    break;
                case OfficePathCommandKind.QuadraticBezierTo:
                    Include(command.ControlPoint1, ref hasPoint, ref left, ref top, ref right, ref bottom);
                    Include(command.Point, ref hasPoint, ref left, ref top, ref right, ref bottom);
                    hasDraw = true;
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    Include(command.ControlPoint1, ref hasPoint, ref left, ref top, ref right, ref bottom);
                    Include(command.ControlPoint2, ref hasPoint, ref left, ref top, ref right, ref bottom);
                    Include(command.Point, ref hasPoint, ref left, ref top, ref right, ref bottom);
                    hasDraw = true;
                    break;
                case OfficePathCommandKind.Close:
                    break;
            }
        }

        double width = right - left;
        double height = bottom - top;
        if (!hasDraw || width <= 0D || height <= 0D) {
            return false;
        }

        List<OfficePathCommand> closedCommands = CloseFilledSubpaths(commands);
        if (TryGetAxisAlignedRectangle(closedCommands, left, top, right, bottom)) {
            clipPath = Rectangle(left, top, width, height);
            return true;
        }

        clipPath = new PdfPageClipPath(left, top, width, height, false, fillRule, closedCommands);
        return true;
    }

    private static bool TryGetAxisAlignedRectangle(
        List<OfficePathCommand> commands,
        double left,
        double top,
        double right,
        double bottom) {
        if (commands.Count < 5 ||
            commands[0].Kind != OfficePathCommandKind.MoveTo ||
            commands[commands.Count - 1].Kind != OfficePathCommandKind.Close) {
            return false;
        }

        // Curves and later subpaths rule out a rectangle before any point list is built.
        for (int i = 1; i < commands.Count - 1; i++) {
            if (commands[i].Kind != OfficePathCommandKind.LineTo) {
                return false;
            }
        }

        var points = new List<OfficePoint>(commands.Count - 1) { commands[0].Point };
        for (int i = 1; i < commands.Count - 1; i++) {

            OfficePoint point = commands[i].Point;
            OfficePoint previous = points[points.Count - 1];
            if (!NearlyEqualRectangleCoordinate(point.X, previous.X) ||
                !NearlyEqualRectangleCoordinate(point.Y, previous.Y)) {
                points.Add(point);
            }
        }

        if (points.Count > 1 &&
            NearlyEqualRectangleCoordinate(points[0].X, points[points.Count - 1].X) &&
            NearlyEqualRectangleCoordinate(points[0].Y, points[points.Count - 1].Y)) {
            points.RemoveAt(points.Count - 1);
        }

        if (points.Count < 4) {
            return false;
        }

        for (int i = 0; i < points.Count; i++) {
            OfficePoint current = points[i];
            OfficePoint next = points[(i + 1) % points.Count];
            bool horizontal = NearlyEqualRectangleCoordinate(current.Y, next.Y) &&
                !NearlyEqualRectangleCoordinate(current.X, next.X);
            bool vertical = NearlyEqualRectangleCoordinate(current.X, next.X) &&
                !NearlyEqualRectangleCoordinate(current.Y, next.Y);
            bool horizontalBoundary = horizontal &&
                (NearlyEqualRectangleCoordinate(current.Y, top) ||
                 NearlyEqualRectangleCoordinate(current.Y, bottom));
            bool verticalBoundary = vertical &&
                (NearlyEqualRectangleCoordinate(current.X, left) ||
                 NearlyEqualRectangleCoordinate(current.X, right));
            if (!horizontalBoundary && !verticalBoundary) {
                return false;
            }
        }

        int cornerMask = 0;
        for (int i = 0; i < points.Count; i++) {
            OfficePoint point = points[i];
            bool isLeft = NearlyEqualRectangleCoordinate(point.X, left);
            bool isRight = NearlyEqualRectangleCoordinate(point.X, right);
            bool isTop = NearlyEqualRectangleCoordinate(point.Y, top);
            bool isBottom = NearlyEqualRectangleCoordinate(point.Y, bottom);
            if ((!isLeft && !isRight) || (!isTop && !isBottom)) {
                continue;
            }

            cornerMask |= isLeft
                ? isTop ? 1 : 2
                : isTop ? 4 : 8;
        }

        if (cornerMask != 15) {
            return false;
        }

        double twiceArea = 0D;
        for (int i = 0; i < points.Count; i++) {
            OfficePoint current = points[i];
            OfficePoint next = points[(i + 1) % points.Count];
            double currentX = current.X - left;
            double currentY = current.Y - top;
            double nextX = next.X - left;
            double nextY = next.Y - top;
            twiceArea += (currentX * nextY) - (nextX * currentY);
        }

        double rectangleTwiceArea = 2D * (right - left) * (bottom - top);
        double areaTolerance = Math.Max(0.000000000000000001D, rectangleTwiceArea * 0.000000001D);
        return Math.Abs(Math.Abs(twiceArea) - rectangleTwiceArea) <= areaTolerance;
    }

    private static bool NearlyEqualRectangleCoordinate(double left, double right) =>
        Math.Abs(left - right) <= 0.0000001D;

    private static List<OfficePathCommand> CloseFilledSubpaths(IReadOnlyList<OfficePathCommand> commands) {
        var closed = new List<OfficePathCommand>(commands.Count + CountImplicitCloses(commands));
        bool hasOpenSubpath = false;
        bool subpathHasDraw = false;
        for (int i = 0; i < commands.Count; i++) {
            OfficePathCommand command = commands[i];
            if (command.Kind == OfficePathCommandKind.MoveTo) {
                if (hasOpenSubpath && subpathHasDraw) {
                    closed.Add(OfficePathCommand.Close());
                }

                hasOpenSubpath = true;
                subpathHasDraw = false;
                closed.Add(command);
                continue;
            }

            closed.Add(command);
            if (command.Kind == OfficePathCommandKind.Close) {
                hasOpenSubpath = false;
                subpathHasDraw = false;
            } else if (command.Kind == OfficePathCommandKind.LineTo ||
                command.Kind == OfficePathCommandKind.QuadraticBezierTo ||
                command.Kind == OfficePathCommandKind.CubicBezierTo) {
                subpathHasDraw = true;
            }
        }

        if (hasOpenSubpath && subpathHasDraw) {
            closed.Add(OfficePathCommand.Close());
        }

        return closed;
    }

    // Mirrors CloseFilledSubpaths so its list is allocated once at the final size.
    private static int CountImplicitCloses(IReadOnlyList<OfficePathCommand> commands) {
        int closes = 0;
        bool hasOpenSubpath = false;
        bool subpathHasDraw = false;
        for (int i = 0; i < commands.Count; i++) {
            OfficePathCommandKind kind = commands[i].Kind;
            if (kind == OfficePathCommandKind.MoveTo) {
                if (hasOpenSubpath && subpathHasDraw) closes++;
                hasOpenSubpath = true;
                subpathHasDraw = false;
            } else if (kind == OfficePathCommandKind.Close) {
                hasOpenSubpath = false;
                subpathHasDraw = false;
            } else if (kind == OfficePathCommandKind.LineTo ||
                kind == OfficePathCommandKind.QuadraticBezierTo ||
                kind == OfficePathCommandKind.CubicBezierTo) {
                subpathHasDraw = true;
            }
        }
        if (hasOpenSubpath && subpathHasDraw) closes++;
        return closes;
    }

    public double X => _state?.X ?? 0D;

    public double Y => _state?.Y ?? 0D;

    public double Width => _state?.Width ?? 0D;

    public double Height => _state?.Height ?? 0D;

    public bool IsRectangle => _state?.IsRectangle ?? false;

    public OfficeFillRule FillRule => _state?.FillRule ?? default;

    public IReadOnlyList<OfficePathCommand> Commands => _state?.Commands!;

    /// <summary>True when <see cref="Commands"/> or the rectangle alone is the exact clip; otherwise it is a superset.</summary>
    internal bool IsExact => _isPrimaryExact && _renderingIntersections == null;

    internal bool ContainsTextClipping => _state?.ContainsTextClipping ?? false;

    /// <summary>How many further paths renderers clip by on top of the primary geometry.</summary>
    internal int RenderingIntersectionCount => _renderingIntersections?.Count ?? 0;

    internal PdfPageClipPath AsTextClippingPath() => WithTextClipping(true);

    internal bool CanProveExactIntersection => _renderingIntersections == null && CanServeAsExactPathClip(this);

    internal bool CanProveNoPositiveAreaIntersection(PdfPageClipPath other) =>
        CanProveNoPositiveAreaIntersection(other, new PdfReadPage.VisualGeometryBudget());

    internal bool CanProveNoPositiveAreaIntersection(
        PdfPageClipPath other,
        PdfReadPage.VisualGeometryBudget geometryBudget) {
        if (!IsExact || !other.IsExact) return false;
        if (geometryBudget.Exceeded || Commands.Count > PdfReadPage.VisualGeometryBudget.MaximumFlattenedPoints ||
            other.Commands.Count > PdfReadPage.VisualGeometryBudget.MaximumFlattenedPoints) {
            geometryBudget.Exhaust();
            return false;
        }
        if (!geometryBudget.TryUseOperations(Commands.Count) ||
            !geometryBudget.TryUseOperations(other.Commands.Count)) return false;
        if (ContainsCurve(Commands) || ContainsCurve(other.Commands)) return false;
        List<List<OfficePoint>> first = GetContours(this);
        List<List<OfficePoint>> second = GetContours(other);
        if (first.Count == 0 || second.Count == 0 ||
            !geometryBudget.TryAddPoints(CountContourPoints(first)) ||
            !geometryBudget.TryAddPoints(CountContourPoints(second))) return false;
        for (int firstIndex = 0; firstIndex < first.Count; firstIndex++) {
            for (int secondIndex = 0; secondIndex < second.Count; secondIndex++) {
                if (ContoursIntersect(first[firstIndex], second[secondIndex], geometryBudget)) return false;
            }
        }
        for (int contourIndex = 0; contourIndex < first.Count; contourIndex++) {
            for (int pointIndex = 0; pointIndex < first[contourIndex].Count; pointIndex++) {
                if (ContainsFilledPoint(second, other.FillRule, first[contourIndex][pointIndex], geometryBudget: geometryBudget)) return false;
            }
        }
        for (int contourIndex = 0; contourIndex < second.Count; contourIndex++) {
            for (int pointIndex = 0; pointIndex < second[contourIndex].Count; pointIndex++) {
                if (ContainsFilledPoint(first, FillRule, second[contourIndex][pointIndex], geometryBudget: geometryBudget)) return false;
            }
        }
        return !geometryBudget.Exceeded;
    }

    private static int CountContourPoints(List<List<OfficePoint>> contours) {
        int count = 0;
        for (int index = 0; index < contours.Count; index++) {
            if (contours[index].Count > int.MaxValue - count) return int.MaxValue;
            count += contours[index].Count;
        }
        return count;
    }

    private static List<List<OfficePoint>> GetContours(PdfPageClipPath path) {
        if (!path.IsRectangle) return FlattenPathContours(path.Commands);
        return new List<List<OfficePoint>> {
            new List<OfficePoint> {
                new OfficePoint(path.X, path.Y),
                new OfficePoint(path.X + path.Width, path.Y),
                new OfficePoint(path.X + path.Width, path.Y + path.Height),
                new OfficePoint(path.X, path.Y + path.Height)
            }
        };
    }

    private static bool ContoursIntersect(
        List<OfficePoint> first,
        List<OfficePoint> second,
        PdfReadPage.VisualGeometryBudget geometryBudget) {
        for (int firstIndex = 0; firstIndex < first.Count; firstIndex++) {
            OfficePoint firstStart = first[firstIndex];
            OfficePoint firstEnd = first[(firstIndex + 1) % first.Count];
            for (int secondIndex = 0; secondIndex < second.Count; secondIndex++) {
                if (!geometryBudget.TryUseOperation()) return true;
                OfficePoint secondStart = second[secondIndex];
                OfficePoint secondEnd = second[(secondIndex + 1) % second.Count];
                if (SegmentsIntersect(firstStart, firstEnd, secondStart, secondEnd)) return true;
            }
        }
        return false;
    }

    private static bool SegmentsIntersect(OfficePoint firstStart, OfficePoint firstEnd, OfficePoint secondStart, OfficePoint secondEnd) {
        double firstA = Cross(firstStart, firstEnd, secondStart);
        double firstB = Cross(firstStart, firstEnd, secondEnd);
        double secondA = Cross(secondStart, secondEnd, firstStart);
        double secondB = Cross(secondStart, secondEnd, firstEnd);
        if (Math.Abs(firstA) <= 0.001D && IsPointOnSegment(secondStart, firstStart, firstEnd) ||
            Math.Abs(firstB) <= 0.001D && IsPointOnSegment(secondEnd, firstStart, firstEnd) ||
            Math.Abs(secondA) <= 0.001D && IsPointOnSegment(firstStart, secondStart, secondEnd) ||
            Math.Abs(secondB) <= 0.001D && IsPointOnSegment(firstEnd, secondStart, secondEnd)) return true;
        return Math.Sign(firstA) != Math.Sign(firstB) && Math.Sign(secondA) != Math.Sign(secondB);
    }

    private static double Cross(OfficePoint start, OfficePoint end, OfficePoint point) =>
        ((end.X - start.X) * (point.Y - start.Y)) - ((end.Y - start.Y) * (point.X - start.X));

    private PdfPageClipPath WithExactness(bool isExact) =>
        _isPrimaryExact == isExact
            ? this
            : new PdfPageClipPath(
                X,
                Y,
                Width,
                Height,
                IsRectangle,
                FillRule,
                Commands,
                isExact,
                ContainsTextClipping,
                renderingIntersections: _renderingIntersections,
                rectangularPrimary: _rectangularPrimary);

    private PdfPageClipPath WithTextClipping(bool containsTextClipping) =>
        ContainsTextClipping == containsTextClipping
            ? this
            : new PdfPageClipPath(
                X,
                Y,
                Width,
                Height,
                IsRectangle,
                FillRule,
                Commands,
                _isPrimaryExact,
                containsTextClipping,
                _canServeAsExactPathClip,
                _renderingIntersections,
                _rectangularPrimary);

    internal PdfPageClipPath WithBounds(PdfPageClipPath bounds) {
        if (_renderingIntersections != null) {
            return WithoutRenderingIntersections().WithBounds(bounds).WithRenderingIntersections(_renderingIntersections);
        }

        if (IsRectangle) {
            return new PdfPageClipPath(bounds.X, bounds.Y, bounds.Width, bounds.Height, true, FillRule, Commands, IsExact, ContainsTextClipping);
        }

        List<OfficePathCommand> clippedCommands = ClipPathCommandsToRectangle(Commands, bounds);
        PdfPageClipPath result = clippedCommands.Count > 0 && TryCreatePath(clippedCommands, FillRule, out PdfPageClipPath clippedPath)
            ? clippedPath
            : Rectangle(bounds.X, bounds.Y, 0D, 0D);
        return result.WithExactness(IsExact &&
            !ContainsCurve(Commands) &&
            HasRepresentableClippedContours(this, result))
            .WithTextClipping(ContainsTextClipping);
    }

    internal PdfPageClipPath Translate(double offsetX, double offsetY) {
        if (_renderingIntersections != null) {
            IntersectionChain? translatedIntersections = null;
            PdfPageClipPath[] intersections = _renderingIntersections.ToArray();
            for (int i = 0; i < intersections.Length; i++) {
                translatedIntersections = new IntersectionChain(intersections[i].Translate(offsetX, offsetY), translatedIntersections);
            }

            return WithoutRenderingIntersections().Translate(offsetX, offsetY).WithRenderingIntersections(translatedIntersections);
        }

        if (IsRectangle) {
            return Rectangle(X - offsetX, Y - offsetY, Width, Height)
                .WithExactness(IsExact)
                .WithTextClipping(ContainsTextClipping);
        }

        var translated = new List<OfficePathCommand>(Commands.Count);
        for (int i = 0; i < Commands.Count; i++) {
            OfficePathCommand command = Commands[i];
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    translated.Add(OfficePathCommand.MoveTo(command.Point.X - offsetX, command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.LineTo:
                    translated.Add(OfficePathCommand.LineTo(command.Point.X - offsetX, command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.QuadraticBezierTo:
                    translated.Add(OfficePathCommand.QuadraticBezierTo(
                        command.ControlPoint1.X - offsetX,
                        command.ControlPoint1.Y - offsetY,
                        command.Point.X - offsetX,
                        command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    translated.Add(OfficePathCommand.CubicBezierTo(
                        command.ControlPoint1.X - offsetX,
                        command.ControlPoint1.Y - offsetY,
                        command.ControlPoint2.X - offsetX,
                        command.ControlPoint2.Y - offsetY,
                        command.Point.X - offsetX,
                        command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.Close:
                    translated.Add(OfficePathCommand.Close());
                    break;
            }
        }

        return new PdfPageClipPath(
            X - offsetX,
            Y - offsetY,
            Width,
            Height,
            false,
            FillRule,
            translated,
            IsExact,
            ContainsTextClipping,
            _canServeAsExactPathClip);
    }

    public OfficeClipPath? ToOfficeClipPath(double primitiveX, double primitiveY) {
        if (!NearlyEqual(X, primitiveX) || !NearlyEqual(Y, primitiveY) || Width <= 0D || Height <= 0D) {
            return null;
        }

        if (IsRectangle || _rectangularPrimary) {
            return AddOfficeClipIntersections(OfficeClipPath.Rectangle(Width, Height), primitiveX, primitiveY);
        }

        OfficeClipPath primary;
        try {
            primary = OfficeClipPath.Path(TranslateCommands(primitiveX, primitiveY), FillRule);
        } catch (ArgumentException) {
            return null;
        }

        return AddOfficeClipIntersections(primary, primitiveX, primitiveY);
    }

    private List<OfficePathCommand> TranslateCommands(double offsetX, double offsetY) {
        var result = new List<OfficePathCommand>(Commands.Count);
        for (int i = 0; i < Commands.Count; i++) {
            OfficePathCommand command = Commands[i];
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo:
                    result.Add(OfficePathCommand.MoveTo(command.Point.X - offsetX, command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.LineTo:
                    result.Add(OfficePathCommand.LineTo(command.Point.X - offsetX, command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.QuadraticBezierTo:
                    result.Add(OfficePathCommand.QuadraticBezierTo(
                        command.ControlPoint1.X - offsetX,
                        command.ControlPoint1.Y - offsetY,
                        command.Point.X - offsetX,
                        command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.CubicBezierTo:
                    result.Add(OfficePathCommand.CubicBezierTo(
                        command.ControlPoint1.X - offsetX,
                        command.ControlPoint1.Y - offsetY,
                        command.ControlPoint2.X - offsetX,
                        command.ControlPoint2.Y - offsetY,
                        command.Point.X - offsetX,
                        command.Point.Y - offsetY));
                    break;
                case OfficePathCommandKind.Close:
                    result.Add(OfficePathCommand.Close());
                    break;
            }
        }

        return result;
    }

    private static void Include(OfficePoint point, ref bool hasPoint, ref double left, ref double top, ref double right, ref double bottom) {
        if (!hasPoint) {
            left = right = point.X;
            top = bottom = point.Y;
            hasPoint = true;
            return;
        }

        if (point.X < left) {
            left = point.X;
        }

        if (point.Y < top) {
            top = point.Y;
        }

        if (point.X > right) {
            right = point.X;
        }

        if (point.Y > bottom) {
            bottom = point.Y;
        }
    }

    private static bool NearlyEqual(double left, double right) => Math.Abs(left - right) <= 0.001D;
}
