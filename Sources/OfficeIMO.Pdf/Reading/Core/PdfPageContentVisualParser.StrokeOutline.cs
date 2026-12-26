using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Limits the points of all stroke outlines of a page, because dashes let a short operator describe very many.</summary>
internal sealed class PdfStrokeOutlineBudget {
    private int _remainingPoints = 4_000_000;

    /// <summary>A stroke given up at its own limit costs its work without leaving points.</summary>
    internal void ChargeFailure() => _remainingPoints = Math.Max(0, _remainingPoints - 100_000);

    internal bool IsSpent => _remainingPoints <= 0;

    internal void Charge(List<List<OfficePoint>> outline) {
        foreach (List<OfficePoint> piece in outline) _remainingPoints = Math.Max(0, _remainingPoints - piece.Count);
    }
}

internal static partial class PdfPageContentVisualParser {
    private sealed partial class Parser {
        // Outlines are flattened in page units; eight steps per point stay below a pixel at print resolution.
        private const double StrokeOutlineDensity = 8D;
        // A pen this close to round needs no outline of its own.
        private const double RoundPenTolerance = 0.01D;
        // Dashes repeating within a quarter of a point cannot be told apart at screen resolution.
        private const double FineDashCycle = 0.25D;
        private const double DotLength = 0.004D;
        private const int MaximumCompoundPaints = 4096;
        private const int MaximumCapPoints = 2_000_000;
        private int _compoundPaints;
        private List<PdfPageVisualPrimitive>? _capturedPrimitives;

        /// <summary>
        /// Lets page drawing replace a stroke that a line width cannot describe by the filled outline of that stroke.
        /// Readers that look for rules and boxes leave it off and keep the authored path.
        /// </summary>
        internal bool OutlinesStrokes { get; init; }

        /// <summary>False when the content is only checked, without the patterns that its visible paint does not use.</summary>
        private bool PaintsPatterns => OutlinesStrokes && !_requireExactType3ShadingProjection;

        internal PdfStrokeOutlineBudget StrokeOutlineBudget { get; init; } = new();

        /// <summary>
        /// Paints fill and stroke of one operator as a single object. A translucent stroke replaces the fill beneath it
        /// instead of mixing with it (ISO 32000-1, 11.7.4.4).
        /// </summary>
        private bool TryPaintCompoundPath(OfficeFillRule fillRule, double paintOrder) {
            if (!OutlinesStrokes || (_state.StrokeOpacity ?? 1D) >= 1D || !(_state.StrokeWidth > 0D) ||
                _capturedPrimitives != null || _compoundPaints >= MaximumCompoundPaints) return false;
            var fills = new List<PdfPageVisualPrimitive>();
            var strokes = new List<PdfPageVisualPrimitive>();
            try {
                _capturedPrimitives = fills;
                PaintCurrentPath(fill: true, stroke: false, fillRule, paintOrder);
                _capturedPrimitives = strokes;
                PaintCurrentPath(fill: false, stroke: true, fillRule, paintOrder);
            } finally {
                _capturedPrimitives = null;
            }
            if (fills.Count == 1 && strokes.Count == 1) {
                _compoundPaints++;
                EmitPrimitive(fills[0].WithCompoundStroke(strokes[0]));
                return true;
            }
            foreach (PdfPageVisualPrimitive primitive in fills) EmitPrimitive(primitive);
            foreach (PdfPageVisualPrimitive primitive in strokes) EmitPrimitive(primitive);
            return true;
        }

        private bool TryPaintStrokeOutline(double paintOrder) {
            if (!OutlinesStrokes || StrokeOutlineBudget.IsSpent ||
                _requireExactType3ShadingProjection && _state.StrokePattern != null || !(_state.StrokeWidth > 0D) ||
                double.IsInfinity(_state.StrokeWidth)) return false;
            Matrix2D matrix = _state.Transform;
            var userToPage = new OfficeTransform(matrix.A, matrix.B, matrix.C, matrix.D, matrix.E, matrix.F)
                .Then(new OfficeTransform(1D, 0D, 0D, -1D, 0D, _pageHeight));
            if (!userToPage.TryInvert(out OfficeTransform pageToUser)) return false;
            List<OfficePoint> dots = CollectDegenerateSubpaths(out bool hasSegments);
            // Butt caps leave nothing of a dot, so the other segments can stay an ordinary stroke.
            bool showsDots = dots.Count > 0 && (!hasSegments || _state.StrokeLineCap != OfficeStrokeLineCap.Butt);
            if (!showsDots && !NeedsStrokeOutline(matrix)) return false;

            if (!hasSegments && dots.Count == 1 && _state.StrokeLineCap == OfficeStrokeLineCap.Round && IsRoundPen(matrix) &&
                _state.StrokePattern == null && _state.StrokeDashStyle == OfficeStrokeDashStyle.Solid && !(_state.StrokeDashPattern?.Array.Count > 0)) {
                // A line shorter than any pixel between two round caps shows the dot without geometry of its own.
                (double x, double y) = ToPdfPoint(dots[0]);
                AddLine((x - DotLength / 2D, y), (x + DotLength / 2D, y), paintOrder);
                return true;
            }

            PdfStrokeDashPattern? dash = _state.StrokeDashPattern is { Array.Count: > 0 } pattern ? pattern : null;
            double? opacity = _state.StrokeOpacity;
            List<List<OfficePoint>>? outline = TryCreateStrokeOutline(dash);
            if (outline == null && dash.HasValue && TryGetFineDashCoverage(dash.Value.Array, matrix, out double coverage)) {
                outline = TryCreateStrokeOutline(null);
                opacity = (opacity ?? 1D) * coverage;
            }
            // Beyond the projection limit the ordinary stroke still shows the path.
            if (outline == null) return false;
            StrokeOutlineBudget.Charge(outline);
            if (outline.Count > 0) PaintStrokeOutline(outline, userToPage, opacity, paintOrder);
            return true;

            List<List<OfficePoint>>? TryCreateStrokeOutline(PdfStrokeDashPattern? applied) {
                try {
                    return CreateStrokeOutline(userToPage, pageToUser, dots, hasSegments, applied);
                } catch (Exception exception) when (exception is NotSupportedException or InvalidOperationException) {
                    StrokeOutlineBudget.ChargeFailure();
                    return null;
                }
            }
        }

        /// <summary>
        /// Gives the painted share of a dash pattern that repeats within a fraction of a pixel. Such a stroke looks like
        /// an even tint, which stands in for dashes too many to outline.
        /// </summary>
        private static bool TryGetFineDashCoverage(IReadOnlyList<double> pattern, Matrix2D matrix, out double coverage) {
            double painted = 0D, cycle = 0D;
            int count = (pattern.Count & 1) == 0 ? pattern.Count : pattern.Count * 2;
            for (int index = 0; index < count; index++) {
                double length = pattern[index % pattern.Count];
                cycle += length;
                if ((index & 1) == 0) painted += length;
            }
            double scale = Math.Sqrt(Math.Max(matrix.A * matrix.A + matrix.B * matrix.B, matrix.C * matrix.C + matrix.D * matrix.D));
            coverage = cycle > 0D ? painted / cycle : 1D;
            return cycle * scale <= FineDashCycle;
        }

        private List<List<OfficePoint>> CreateStrokeOutline(OfficeTransform userToPage, OfficeTransform pageToUser,
            List<OfficePoint> dots, bool hasSegments, PdfStrokeDashPattern? dash) {
            double density = OfficeStrokeGeometry.LocalFlatteningDensity(userToPage, StrokeOutlineDensity);
            double width = _state.StrokeWidth;
            OfficeStrokeLineCap cap = _state.StrokeLineCap ?? OfficeStrokeLineCap.Butt;
            OfficeStrokeLineJoin join = _state.StrokeLineJoin ?? OfficeStrokeLineJoin.Miter;
            var outline = new List<List<OfficePoint>>();
            if (dash.HasValue) ChargeStrokeDashProjection(dash.Value.Array.Count);
            if (hasSegments) {
                var userCommands = new List<OfficePathCommand>(_pathCommands.Count);
                foreach (OfficePathCommand command in _pathCommands) userCommands.Add(TransformCommand(command, pageToUser));
                var contours = new List<OfficeFlattenedPathContour>();
                foreach (OfficeFlattenedPathContour contour in OfficePathFlattener.Flatten(userCommands, 0D, 0D, 1D, pixelsPerUnit: density)) {
                    if (HasExtent(contour.Points)) contours.Add(contour);
                }
                (double left, double top, double right, double bottom) = GetUserPageBounds(pageToUser);
                outline = OfficeStrokeGeometry.Create(contours, width, cap, join, _state.MiterLimit,
                    dash?.Array, dash?.Phase ?? 0D, density, left, top, right, bottom);
            }
            if (cap == OfficeStrokeLineCap.Round && StartsPainted(dash)) {
                int capPoints = 0;
                var style = new OfficeStrokeOutlineOptions {
                    ChargePoints = count => {
                        capPoints += count;
                        if (capPoints > MaximumCapPoints) throw new NotSupportedException("The dots of one stroke exceed the outline limit.");
                    }
                };
                foreach (OfficePoint dot in dots) {
                    _operationCheck?.Invoke();
                    OfficePoint center = pageToUser.TransformPoint(dot);
                    OfficeRasterStroker.AddCap(outline, center, new OfficePoint(-1D, 0D), width / 2D, OfficeStrokeOutlineCap.Round, density, style);
                    OfficeRasterStroker.AddCap(outline, center, new OfficePoint(1D, 0D), width / 2D, OfficeStrokeOutlineCap.Round, density, style);
                }
            }
            return outline;
        }

        /// <summary>A dot has no length to leave a gap of the dash pattern, so it shows only where the pattern starts painted.</summary>
        private static bool StartsPainted(PdfStrokeDashPattern? dash) {
            if (!dash.HasValue) return true;
            IReadOnlyList<double> pattern = dash.Value.Array;
            if ((pattern.Count & 1) != 0) pattern = pattern.Concat(pattern).ToArray();
            double cycle = pattern.Sum();
            return !(cycle > 0D) || OfficeStrokeGeometry.TouchesPaintedDash(dash.Value.Phase, pattern, cycle);
        }

        private void PaintStrokeOutline(List<List<OfficePoint>> outline, OfficeTransform userToPage, double? opacity, double paintOrder) {
            var commands = new List<OfficePathCommand>();
            double left = double.PositiveInfinity, top = double.PositiveInfinity;
            double right = double.NegativeInfinity, bottom = double.NegativeInfinity;
            foreach (List<OfficePoint> piece in outline) {
                for (int index = 0; index < piece.Count; index++) {
                    OfficePoint point = userToPage.TransformPoint(piece[index]);
                    left = Math.Min(left, point.X); right = Math.Max(right, point.X);
                    top = Math.Min(top, point.Y); bottom = Math.Max(bottom, point.Y);
                    commands.Add(index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point));
                }
                commands.Add(OfficePathCommand.Close());
            }

            OfficeLinearGradient? gradient = null;
            OfficeRadialGradient? radialGradient = null;
            if (_state.StrokePattern is PdfPageShadingPatternResource pattern) {
                if (pattern.Shading.FunctionShading is PdfFunctionShading field) {
                    PaintPatternField(field, pattern, _strokePatternPaintTransform, commands, OfficeFillRule.NonZero,
                        left, top, right - left, bottom - top, opacity, paintOrder);
                    return;
                }
                CreateShadingGradients(pattern, _strokePatternPaintTransform, left, top, right - left, bottom - top, out gradient, out radialGradient);
                if (gradient == null && radialGradient == null) return;
            }
            PdfPageTilingPatternPaint? tiling = CreateTilingPatternPaint(_strokeTilingPattern, _strokeTilingTint, _strokePatternPaintTransform, opacity);
            if (PdfPageVisualPrimitive.TryCreatePath(commands,
                gradient == null && radialGradient == null && tiling == null ? _state.StrokeColor : null,
                gradient, radialGradient, null, null, null, 0D, OfficeStrokeDashStyle.Solid, null, null,
                opacity, null, OfficeFillRule.NonZero, _state.ClipPath, paintOrder, tiling, null,
                retainPathCommands: false, out PdfPageVisualPrimitive primitive)) AddPrimitive(primitive);
        }

        private bool NeedsSeparateStroke() =>
            _state.StrokeWidth > 0D && !double.IsInfinity(_state.StrokeWidth) &&
            (CollectDegenerateSubpaths(out _).Count > 0 || NeedsStrokeOutline(_state.Transform));

        private bool NeedsStrokeOutline(Matrix2D matrix) {
            if (_state.StrokePattern is PdfPageShadingPatternResource pattern &&
                (pattern.Shading.FunctionShading != null || _state.StrokeDashStyle != OfficeStrokeDashStyle.Solid ||
                 pattern.Shading.IsRadial && !IsSupportedShadingStrokeTransform(pattern, _strokePatternPaintTransform))) return true;
            double left = double.PositiveInfinity, top = double.PositiveInfinity;
            double right = double.NegativeInfinity, bottom = double.NegativeInfinity;
            foreach (OfficePathCommand command in _pathCommands) {
                if (command.Kind == OfficePathCommandKind.Close) continue;
                Include(command.Point);
                if (command.Kind is OfficePathCommandKind.CubicBezierTo or OfficePathCommandKind.QuadraticBezierTo) Include(command.ControlPoint1);
                if (command.Kind == OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint2);
            }
            bool singleLine = TryGetSingleLinePath(out OfficePoint start, out OfficePoint end);
            // A path without height or width has no bounding area, and one beyond the page is not drawn at all,
            // although the joins and half the width of either can still show.
            if (!singleLine && (right - left <= 0D || bottom - top <= 0D)) return true;
            if (_pageWidth > 0D && _pageHeight > 0D && (left >= _pageWidth || right <= 0D || top >= _pageHeight || bottom <= 0D)) return true;
            if (IsRoundPen(matrix)) return false;
            // The width of one line follows its direction, so only its caps can differ from the round pen's.
            bool alignedLine = singleLine && (start.X == end.X || start.Y == end.Y) &&
                (matrix.B == 0D && matrix.C == 0D || matrix.A == 0D && matrix.D == 0D);
            return !alignedLine || (_state.StrokeLineCap ?? OfficeStrokeLineCap.Butt) != OfficeStrokeLineCap.Butt || _hasInexactDash;

            void Include(OfficePoint point) {
                left = Math.Min(left, point.X); right = Math.Max(right, point.X);
                top = Math.Min(top, point.Y); bottom = Math.Max(bottom, point.Y);
            }
        }

        /// <summary>True when the matrix scales every direction alike, so a line width describes the pen.</summary>
        private static bool IsRoundPen(Matrix2D matrix) {
            double first = matrix.A * matrix.A + matrix.B * matrix.B, second = matrix.C * matrix.C + matrix.D * matrix.D;
            double dot = matrix.A * matrix.C + matrix.B * matrix.D, mean = (first + second) / 2D;
            double spread = Math.Sqrt((first - second) * (first - second) / 4D + dot * dot);
            return spread <= mean * RoundPenTolerance;
        }

        /// <summary>
        /// Finds subpaths whose points all coincide. Round caps paint them as a dot and other caps paint nothing
        /// (ISO 32000-1, 8.5.3.2); a lone move is no subpath to stroke.
        /// </summary>
        private List<OfficePoint> CollectDegenerateSubpaths(out bool hasSegments) {
            var dots = new List<OfficePoint>();
            bool segments = false, open = false, drawn = false, extended = false;
            OfficePoint start = default;
            foreach (OfficePathCommand command in _pathCommands) {
                switch (command.Kind) {
                    case OfficePathCommandKind.MoveTo:
                        Finish();
                        start = command.Point;
                        open = true;
                        break;
                    case OfficePathCommandKind.Close:
                        drawn |= open;
                        // Closing again adds nothing; a segment that follows continues from the same start.
                        Finish();
                        break;
                    default:
                        drawn = true;
                        extended |= !SamePoint(start, command.Point) ||
                            command.Kind != OfficePathCommandKind.LineTo && !SamePoint(start, command.ControlPoint1) ||
                            command.Kind == OfficePathCommandKind.CubicBezierTo && !SamePoint(start, command.ControlPoint2);
                        break;
                }
            }
            Finish();
            hasSegments = segments;
            return dots;

            void Finish() {
                if (drawn && extended) segments = true;
                else if (drawn) dots.Add(start);
                open = drawn = extended = false;
            }
        }

        private static bool SamePoint(OfficePoint a, OfficePoint b) => Math.Abs(a.X - b.X) <= 1E-9D && Math.Abs(a.Y - b.Y) <= 1E-9D;

        private static bool HasExtent(IReadOnlyList<OfficePoint> points) {
            for (int index = 1; index < points.Count; index++) if (!points[index].Equals(points[0])) return true;
            return false;
        }

        private static OfficePathCommand TransformCommand(OfficePathCommand command, OfficeTransform transform) {
            switch (command.Kind) {
                case OfficePathCommandKind.MoveTo: return OfficePathCommand.MoveTo(transform.TransformPoint(command.Point));
                case OfficePathCommandKind.LineTo: return OfficePathCommand.LineTo(transform.TransformPoint(command.Point));
                case OfficePathCommandKind.QuadraticBezierTo:
                    return OfficePathCommand.QuadraticBezierTo(transform.TransformPoint(command.ControlPoint1), transform.TransformPoint(command.Point));
                case OfficePathCommandKind.CubicBezierTo:
                    return OfficePathCommand.CubicBezierTo(transform.TransformPoint(command.ControlPoint1),
                        transform.TransformPoint(command.ControlPoint2), transform.TransformPoint(command.Point));
                default: return command;
            }
        }

        private (double Left, double Top, double Right, double Bottom) GetUserPageBounds(OfficeTransform pageToUser) {
            if (!(_pageWidth > 0D) || !(_pageHeight > 0D)) return (double.MinValue / 4D, double.MinValue / 4D, double.MaxValue / 4D, double.MaxValue / 4D);
            var horizontal = new PdfDoubleAggregate();
            var vertical = new PdfDoubleAggregate();
            foreach (OfficePoint corner in new[] { new OfficePoint(0D, 0D), new OfficePoint(_pageWidth, 0D), new OfficePoint(0D, _pageHeight), new OfficePoint(_pageWidth, _pageHeight) }) {
                OfficePoint point = pageToUser.TransformPoint(corner);
                horizontal.Add(point.X);
                vertical.Add(point.Y);
            }
            return (horizontal.Minimum, vertical.Minimum, horizontal.Maximum, vertical.Maximum);
        }
    }
}
