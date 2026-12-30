using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    /// <summary>
    /// Collects the borders a reader would see on a page painted the way spreadsheet and word-processor exports
    /// paint tables: cell fills first, then borders as strokes or thin filled rectangles in several colours.
    /// A border counts when its colour stands out from the fill beneath it, and the parts a later opaque fill
    /// or image paints over are removed. These rulings feed lattice recovery only; the strict collector alone
    /// decides whether existing text-table geometry may be refined.
    /// </summary>
    private sealed class LatticeRulingCollector {
        // Borders wider than this read as cell fills rather than rules.
        private const double MaximumRuleThickness = 2D;
        private const double MinimumRuleLength = 1D;
        private const int MaximumFills = 65_536;
        private const int MaximumRules = 32_768;
        // Colour channels closer than this are treated as the same paint (white borders on a white page).
        private const int MinimumContrast = 16;
        private const int BucketsPerAxis = 32;
        // Above this many cell-sized boxes in one path, nesting (holes) is not checked and the boxes are not cover.
        private const int MaximumCompoundBoxes = 256;

        private readonly double _pageWidth;
        private readonly double _pageHeight;
        private readonly Func<double, double, (double X, double Y)> _toReadingPoint;
        private readonly PdfChunkedList<Rule> _rules = new();
        private readonly List<Fill> _fills = new();
        private bool _overflow;
        private bool _tooMany;

        internal LatticeRulingCollector(double pageWidth, double pageHeight, Func<double, double, (double X, double Y)> toReadingPoint) {
            _pageWidth = pageWidth;
            _pageHeight = pageHeight;
            _toReadingPoint = toReadingPoint;
        }

        internal void Add(PdfPageVisualPrimitive primitive, PdfUnderstandingPageContext context) {
            if (_overflow) return;
            // Borders are optional: a page that needs more work than their budget keeps its text tables.
            try {
                using (context.UseBorderBudget()) AddPrimitive(primitive, context);
            } catch (OfficeLimitExceededException) when (context.IsBorderBudgetExhausted) {
                _overflow = _tooMany = true;
            }
        }

        private void AddPrimitive(PdfPageVisualPrimitive primitive, PdfUnderstandingPageContext context) {
            context.ConsumeWork();
            var clip = new PdfVisualBounds(0D, 0D, _pageWidth, _pageHeight);
            if (primitive.ClipPath is PdfPageClipPath clipPath) {
                // Only an exact rectangle says which part of the paint shows.
                if (clipPath.ContainsTextClipping || !clipPath.IsRectangle || !clipPath.IsExact) return;
                if (!IsFinite(clipPath.X) || !IsFinite(clipPath.Y) || !IsFinite(clipPath.Width) || !IsFinite(clipPath.Height)) return;
                clip = new PdfVisualBounds(Math.Max(clip.Left, clipPath.X), Math.Max(clip.Top, clipPath.Y),
                    Math.Min(clip.Right, clipPath.X + clipPath.Width), Math.Min(clip.Bottom, clipPath.Y + clipPath.Height));
                if (clip.Right <= clip.Left || clip.Bottom <= clip.Top) return;
            }
            double order = primitive.PaintOrder;
            // One primitive paints its fill first and its stroke over it.
            if (primitive.HasFillPaint) AddFill(primitive, clip, order, context);
            if (primitive.HasStrokePaint) AddStroke(primitive, clip, order, context);
        }

        private void AddFill(PdfPageVisualPrimitive primitive, PdfVisualBounds clip, double order, PdfUnderstandingPageContext context) {
            double opacity = primitive.FillOpacity ?? 1D;
            if (!IsFinite(opacity) || opacity <= 0D) return;
            bool solid = primitive.FillColor is { } fillColor && fillColor.A == byte.MaxValue &&
                primitive.FillGradient is null && primitive.FillRadialGradient is null &&
                primitive.FillTilingPattern is null && primitive.FunctionPaint is null && !primitive.IsSelfColoredShading;
            OfficeColor? color = solid ? primitive.FillColor : null;
            // A tiling pattern may leave gaps between its cells, so it neither covers nor sets a known backdrop.
            double alpha = primitive.FillTilingPattern is not null ? 0D
                : Math.Min(opacity, 1D) * (primitive.FillColor is { } paint ? paint.A / 255D : 1D);
            if (primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle) {
                AddFilledBox(primitive.X, primitive.Y, primitive.X + primitive.Width, primitive.Y + primitive.Height,
                    clip, order, FillPhase, color, alpha);
                return;
            }
            if (primitive.Kind != PdfPageVisualPrimitiveKind.Path) return;
            var boxes = new List<(double Left, double Top, double Right, double Bottom)>();
            // Which way each box winds (the sign of its area), so the fill rule can tell a hole from more paint.
            var windings = new List<int>();
            // Producers fill many borders as one path of box subpaths. Each axis-aligned box counts on its own;
            // curved or slanted subpaths are artwork. Their outline is not modelled, so where an opaque one
            // reaches a border painted before it the page is not read (see below).
            var shapes = new List<(double Left, double Top, double Right, double Bottom)>();
            OfficePoint first = default, previous = default;
            int corners = 0;
            double left = 0D, top = 0D, right = 0D, bottom = 0D, area = 0D;
            bool open = false, box = false;
            foreach (OfficePathCommand command in primitive.PathCommands) {
                context.ConsumeWork();
                switch (command.Kind) {
                    case OfficePathCommandKind.MoveTo:
                        CloseBox();
                        first = previous = command.Point;
                        left = right = first.X; top = bottom = first.Y;
                        corners = 1;
                        area = 0D;
                        open = box = true;
                        break;
                    case OfficePathCommandKind.LineTo when open:
                        if (!Orthogonal(previous, command.Point)) box = false;
                        area += previous.X * command.Point.Y - command.Point.X * previous.Y;
                        previous = command.Point;
                        left = Math.Min(left, previous.X); right = Math.Max(right, previous.X);
                        top = Math.Min(top, previous.Y); bottom = Math.Max(bottom, previous.Y);
                        corners++;
                        break;
                    case OfficePathCommandKind.Close when open:
                        CloseBox();
                        break;
                    case OfficePathCommandKind.QuadraticBezierTo when open:
                    case OfficePathCommandKind.CubicBezierTo when open:
                        // The curve lies inside the hull of its points.
                        Extend(command.ControlPoint1);
                        if (command.Kind == OfficePathCommandKind.CubicBezierTo) Extend(command.ControlPoint2);
                        Extend(command.Point);
                        previous = command.Point;
                        box = false;
                        break;
                    default:
                        box = false;
                        break;
                }
            }
            CloseBox();
            if (alpha >= 1D && shapes.Count > 0 && _rules.Count > 0 && ReachesEarlierRule(shapes, clip, context)) {
                _overflow = true;
                return;
            }
            // A box inside another box of the same path is a hole (a frame), not more paint: such a path still
            // draws its thin bars as borders but covers nothing.
            int cellSized = 0;
            foreach (var candidate in boxes) {
                if (Math.Min(candidate.Right - candidate.Left, candidate.Bottom - candidate.Top) > MaximumRuleThickness) cellSized++;
            }
            if (cellSized is > 1 and <= MaximumCompoundBoxes) context.ConsumeWork(1L + (long)cellSized * boxes.Count / 8);
            bool cover = cellSized <= 1 || (cellSized <= MaximumCompoundBoxes && !HasNestedBox(boxes));
            if (!cover && alpha >= 1D) {
                // An opaque frame paints the ring around its hole. One hole is four bands; with more, the painted
                // area is not modelled, so a border drawn before it may be hidden and the page is not read. Under
                // the nonzero rule an inner box winding the same way as the outer one is no hole: the whole outer
                // box is painted.
                if (cellSized == 2 && TryFrame(boxes, out int outerIndex, out int holeIndex)) {
                    var outer = boxes[outerIndex];
                    var hole = boxes[holeIndex];
                    if (primitive.FillRule == OfficeFillRule.NonZero && windings[outerIndex] == windings[holeIndex]) {
                        AddFilledBox(outer.Left, outer.Top, outer.Right, outer.Bottom, clip, order, FillPhase, color, alpha);
                    } else {
                        AddFilledBox(outer.Left, outer.Top, outer.Right, hole.Top, clip, order, FillPhase, color, alpha);
                        AddFilledBox(outer.Left, hole.Bottom, outer.Right, outer.Bottom, clip, order, FillPhase, color, alpha);
                        AddFilledBox(outer.Left, hole.Top, hole.Left, hole.Bottom, clip, order, FillPhase, color, alpha);
                        AddFilledBox(hole.Right, hole.Top, outer.Right, hole.Bottom, clip, order, FillPhase, color, alpha);
                    }
                } else if (_rules.Count > 0) {
                    _overflow = true;
                    return;
                }
            }
            foreach (var found in boxes) {
                context.ConsumeWork();
                bool rule = Math.Min(found.Right - found.Left, found.Bottom - found.Top) <= MaximumRuleThickness;
                if (rule || cover) AddFilledBox(found.Left, found.Top, found.Right, found.Bottom, clip, order, FillPhase, color, alpha);
                if (_overflow) return;
            }

            void CloseBox() {
                if (open && box && Orthogonal(previous, first) && corners is >= 4 and <= 5) {
                    boxes.Add((left, top, right, bottom));
                    windings.Add(Math.Sign(area + previous.X * first.Y - first.X * previous.Y));
                } else if (open && right > left && bottom > top) {
                    shapes.Add((left, top, right, bottom));
                }
                open = box = false;
            }

            void Extend(OfficePoint point) {
                left = Math.Min(left, point.X); right = Math.Max(right, point.X);
                top = Math.Min(top, point.Y); bottom = Math.Max(bottom, point.Y);
            }

            static bool TryFrame(List<(double Left, double Top, double Right, double Bottom)> boxes, out int outer, out int hole) {
                outer = hole = -1;
                for (int index = 0; index < boxes.Count; index++) {
                    var box = boxes[index];
                    if (Math.Min(box.Right - box.Left, box.Bottom - box.Top) <= MaximumRuleThickness) continue;
                    if (outer < 0) { outer = index; continue; }
                    var current = boxes[outer];
                    if (box.Left <= current.Left && box.Right >= current.Right && box.Top <= current.Top && box.Bottom >= current.Bottom) { hole = outer; outer = index; }
                    else hole = index;
                }
                if (outer < 0 || hole < 0) return false;
                var o = boxes[outer];
                var h = boxes[hole];
                return h.Left >= o.Left && h.Right <= o.Right && h.Top >= o.Top && h.Bottom <= o.Bottom;
            }

            static bool HasNestedBox(List<(double Left, double Top, double Right, double Bottom)> boxes) {
                for (int outer = 0; outer < boxes.Count; outer++) {
                    var a = boxes[outer];
                    if (Math.Min(a.Right - a.Left, a.Bottom - a.Top) <= MaximumRuleThickness) continue;
                    for (int inner = 0; inner < boxes.Count; inner++) {
                        var b = boxes[inner];
                        if (inner != outer && Math.Min(b.Right - b.Left, b.Bottom - b.Top) > MaximumRuleThickness &&
                            b.Left >= a.Left && b.Right <= a.Right && b.Top >= a.Top && b.Bottom <= a.Bottom) return true;
                    }
                }
                return false;
            }
        }

        // Whether the box around any of these shapes (cut to the clip) touches a border collected so far.
        private bool ReachesEarlierRule(List<(double Left, double Top, double Right, double Bottom)> shapes, PdfVisualBounds clip,
            PdfUnderstandingPageContext context) {
            foreach (var shape in shapes) {
                double left = Math.Max(shape.Left, clip.Left), right = Math.Min(shape.Right, clip.Right);
                double top = Math.Max(shape.Top, clip.Top), bottom = Math.Min(shape.Bottom, clip.Bottom);
                if (!IsFinite(left) || !IsFinite(right) || !IsFinite(top) || !IsFinite(bottom) || right <= left || bottom <= top) continue;
                (double X, double Y) a = _toReadingPoint(left, top), b = _toReadingPoint(right, bottom);
                double x0 = Math.Min(a.X, b.X), x1 = Math.Max(a.X, b.X), y0 = Math.Min(a.Y, b.Y), y1 = Math.Max(a.Y, b.Y);
                for (int ruleIndex = 0; ruleIndex < _rules.Count; ruleIndex++) {
                    Rule rule = _rules[ruleIndex];
                    context.ConsumeWork();
                    bool reaches = rule.Horizontal
                        ? rule.Lo < x1 && rule.Hi > x0 && rule.Position + rule.Half > y0 && rule.Position - rule.Half < y1
                        : rule.Lo < y1 && rule.Hi > y0 && rule.Position + rule.Half > x0 && rule.Position - rule.Half < x1;
                    if (reaches) return true;
                }
            }
            return false;
        }

        private void AddFilledBox(double x1, double y1, double x2, double y2, PdfVisualBounds clip, double order, int phase,
            OfficeColor? color, double alpha) {
            double left = Math.Max(Math.Min(x1, x2), clip.Left), right = Math.Min(Math.Max(x1, x2), clip.Right);
            double top = Math.Max(Math.Min(y1, y2), clip.Top), bottom = Math.Min(Math.Max(y1, y2), clip.Bottom);
            if (!IsFinite(left) || !IsFinite(right) || !IsFinite(top) || !IsFinite(bottom) || right <= left || bottom <= top) return;
            double width = right - left, height = bottom - top;
            double thickness = Math.Min(width, height), length = Math.Max(width, height);
            if (thickness <= MaximumRuleThickness && length >= Math.Max(MinimumRuleLength, thickness * 2D) && color.HasValue) {
                // Producers leave the joint square out of the bars on either side of it; extending each bar
                // by its thickness reconnects them.
                if (width >= height) AddRule(left - height, top + height / 2D, right + height, top + height / 2D, height, order, phase, color.Value, alpha);
                else AddRule(left + width / 2D, top - width, left + width / 2D, bottom + width, width, order, phase, color.Value, alpha);
                return;
            }
            if (thickness <= MaximumRuleThickness) return;
            if (_fills.Count >= MaximumFills) { _overflow = _tooMany = true; return; }
            (double X, double Y) a = _toReadingPoint(left, top), b = _toReadingPoint(right, bottom);
            _fills.Add(new Fill(Math.Min(a.X, b.X), Math.Min(a.Y, b.Y), Math.Max(a.X, b.X), Math.Max(a.Y, b.Y), order, phase, color, alpha));
        }

        private void AddStroke(PdfPageVisualPrimitive primitive, PdfVisualBounds clip, double order, PdfUnderstandingPageContext context) {
            double opacity = primitive.StrokeOpacity ?? 1D;
            double width = primitive.StrokeWidth;
            // Wider strokes are cover, not borders (see AddClippedRule). Dashes leave gaps the centre line does not
            // show, so dashed paint is neither.
            if (!IsFinite(opacity) || opacity <= 0D || !IsFinite(width) || width <= 0D ||
                primitive.StrokeColor is not { } color || color.A == 0 ||
                primitive.StrokeGradient is not null || primitive.StrokeRadialGradient is not null ||
                primitive.StrokeTilingPattern is not null ||
                primitive.StrokeDashStyle != OfficeStrokeDashStyle.Solid || primitive.StrokeDashPattern is { Array.Count: > 0 }) return;
            double alpha = Math.Min(opacity, 1D) * (color.A / 255D);
            if (primitive.Kind == PdfPageVisualPrimitiveKind.Line) {
                AddClippedRule(primitive.X1, primitive.Y1, primitive.X2, primitive.Y2, width, clip, order, color, alpha, context);
                return;
            }
            if (primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle) {
                double right = primitive.X + primitive.Width, bottom = primitive.Y + primitive.Height;
                AddClippedRule(primitive.X, primitive.Y, right, primitive.Y, width, clip, order, color, alpha, context);
                AddClippedRule(right, primitive.Y, right, bottom, width, clip, order, color, alpha, context);
                AddClippedRule(right, bottom, primitive.X, bottom, width, clip, order, color, alpha, context);
                AddClippedRule(primitive.X, bottom, primitive.X, primitive.Y, width, clip, order, color, alpha, context);
                return;
            }
            OfficePoint? previous = null, start = null;
            foreach (OfficePathCommand command in primitive.PathCommands) {
                context.ConsumeWork();
                if (command.Kind == OfficePathCommandKind.MoveTo) previous = start = command.Point;
                else if (command.Kind == OfficePathCommandKind.LineTo && previous.HasValue) {
                    AddClippedRule(previous.Value.X, previous.Value.Y, command.Point.X, command.Point.Y, width, clip, order, color, alpha, context);
                    previous = command.Point;
                } else if (command.Kind == OfficePathCommandKind.Close && previous.HasValue && start.HasValue) {
                    AddClippedRule(previous.Value.X, previous.Value.Y, start.Value.X, start.Value.Y, width, clip, order, color, alpha, context);
                    previous = start;
                } else {
                    // Curves are artwork; keep the straight pieces already read and skip the rest of the path.
                    return;
                }
            }
        }

        private void AddClippedRule(double x1, double y1, double x2, double y2, double thickness, PdfVisualBounds clip,
            double order, OfficeColor color, double alpha, PdfUnderstandingPageContext context) {
            if (!IsFinite(x1) || !IsFinite(y1) || !IsFinite(x2) || !IsFinite(y2)) return;
            if (Math.Abs(y1 - y2) <= TableDetector.RulingTolerance) {
                if (y1 < clip.Top || y1 > clip.Bottom) return;
                double from = Math.Max(Math.Min(x1, x2), clip.Left), to = Math.Min(Math.Max(x1, x2), clip.Right);
                if (to <= from) return;
                x1 = from; x2 = to; y2 = y1;
            } else if (Math.Abs(x1 - x2) <= TableDetector.RulingTolerance) {
                if (x1 < clip.Left || x1 > clip.Right) return;
                double from = Math.Max(Math.Min(y1, y2), clip.Top), to = Math.Min(Math.Max(y1, y2), clip.Bottom);
                if (to <= from) return;
                y1 = from; y2 = to; x2 = x1;
            } else {
                // A wide opaque slanted stroke over an earlier border hides part of it along an outline that is not
                // modelled, so the page's borders are not trusted. A thin one crosses a border without hiding it.
                if (thickness > MaximumRuleThickness && alpha >= 1D && _rules.Count > 0) {
                    double half = thickness / 2D;
                    var reach = new List<(double Left, double Top, double Right, double Bottom)>(1) {
                        (Math.Min(x1, x2) - half, Math.Min(y1, y2) - half, Math.Max(x1, x2) + half, Math.Max(y1, y2) + half)
                    };
                    if (ReachesEarlierRule(reach, clip, context)) _overflow = true;
                }
                return;
            }
            if (thickness > MaximumRuleThickness) {
                // A wide stroke paints a band over whatever lies beneath it.
                double half = thickness / 2D;
                if (y1 == y2) AddFilledBox(x1, y1 - half, x2, y1 + half, clip, order, StrokePhase, color, alpha);
                else AddFilledBox(x1 - half, y1, x1 + half, y2, clip, order, StrokePhase, color, alpha);
                return;
            }
            AddRule(x1, y1, x2, y2, thickness, order, StrokePhase, color, alpha);
        }

        private void AddRule(double x1, double y1, double x2, double y2, double thickness, double order, int phase, OfficeColor color, double alpha) {
            if (_rules.Count >= MaximumRules) { _overflow = _tooMany = true; return; }
            (double X, double Y) a = _toReadingPoint(x1, y1), b = _toReadingPoint(x2, y2);
            if (!IsFinite(a.X) || !IsFinite(a.Y) || !IsFinite(b.X) || !IsFinite(b.Y)) return;
            bool horizontal = Math.Abs(a.Y - b.Y) <= Math.Abs(a.X - b.X);
            double lo = horizontal ? Math.Min(a.X, b.X) : Math.Min(a.Y, b.Y);
            double hi = horizontal ? Math.Max(a.X, b.X) : Math.Max(a.Y, b.Y);
            if (hi - lo < MinimumRuleLength) return;
            double position = horizontal ? (a.Y + b.Y) / 2D : (a.X + b.X) / 2D;
            _rules.Add(new Rule(horizontal, position, lo, hi, thickness / 2D, order, phase, color, alpha));
        }

        internal IReadOnlyList<PdfTableRuling> Build(PdfUnderstandingPageContext context) {
            if (_tooMany) context.SkippedTableBorders = true;
            if (_overflow || _rules.Count < 4) return Array.Empty<PdfTableRuling>();
            try {
                using (context.UseBorderBudget()) return BuildVisible(context);
            } catch (OfficeLimitExceededException) when (context.IsBorderBudgetExhausted) {
                context.SkippedTableBorders = true;
                return Array.Empty<PdfTableRuling>();
            }
        }

        private IReadOnlyList<PdfTableRuling> BuildVisible(PdfUnderstandingPageContext context) {
            List<Fill> fills = _fills;
            double? sourceHeight = null;
            foreach (PdfImagePlacement image in context.ImagePlacements) {
                context.ConsumeWork();
                if (!IsFinite(image.X) || !IsFinite(image.Y) || !IsFinite(image.Width) || !IsFinite(image.Height)) continue;
                // Placements are bottom-origin page space; clip paths are top-origin, measured from the page height.
                double left = image.X, low = image.Y, right = image.X + image.Width, high = image.Y + image.Height;
                // An image shows only inside its clip.
                if (image.ClipPath is PdfPageClipPath clip) {
                    if (!IsFinite(clip.X) || !IsFinite(clip.Y) || !IsFinite(clip.Width) || !IsFinite(clip.Height)) continue;
                    sourceHeight ??= context.Page.GetPageSizeInPoints().Height;
                    left = Math.Max(left, clip.X); right = Math.Min(right, clip.X + clip.Width);
                    low = Math.Max(low, sourceHeight.Value - (clip.Y + clip.Height)); high = Math.Min(high, sourceHeight.Value - clip.Y);
                    if (right <= left || high <= low) continue;
                }
                (double X, double Y) a = ToFrame(left, low), b = ToFrame(right, high);
                // An image clipped to anything but an exact rectangle, or with transparent pixels, may show less
                // than its box: it is not cover.
                // A rotated or sheared image fills only part of its bounding box, so only an upright (or quarter-turned)
                // placement is cover.
                bool opaque = image.EffectiveOpacity >= 1D && (image.ClipPath is not PdfPageClipPath shape || (shape.IsRectangle && shape.IsExact)) &&
                    AxisAligned(image) && context.Page.PaintsEveryPixel(image);
                fills.Add(new Fill(Math.Min(a.X, b.X), Math.Min(a.Y, b.Y), Math.Max(a.X, b.X), Math.Max(a.Y, b.Y),
                    image.PaintOrder, FillPhase, null, opaque ? 1D : 0D));
            }
            using var index = new FillIndex(fills, context);
            // Rules by orientation and whole-point position, so a rule finds the later rules painted over it.
            var byLine = new Dictionary<long, List<int>>();
            for (int ruleIndex = 0; ruleIndex < _rules.Count; ruleIndex++) {
                long key = LineKey(_rules[ruleIndex].Horizontal, _rules[ruleIndex].Position);
                if (!byLine.TryGetValue(key, out List<int>? list)) byLine.Add(key, list = new List<int>());
                list.Add(ruleIndex);
            }
            var result = new List<PdfTableRuling>(Math.Min(_rules.Count, 1024));
            var cuts = new List<(double From, double To)>();
            var candidates = new List<int>();
            var under = new List<(double From, double To, Fill Fill)>();
            var over = new List<(double From, double To, double Alpha)>();
            var breaks = new List<double>();
            for (int ruleIndex = 0; ruleIndex < _rules.Count; ruleIndex++) {
                Rule rule = _rules[ruleIndex];
                context.ConsumeWork();
                cuts.Clear();
                under.Clear();
                over.Clear();
                double left = rule.Horizontal ? rule.Lo : rule.Position - rule.Half;
                double right = rule.Horizontal ? rule.Hi : rule.Position + rule.Half;
                double bottom = rule.Horizontal ? rule.Position - rule.Half : rule.Lo;
                double top = rule.Horizontal ? rule.Position + rule.Half : rule.Hi;
                index.Query(left, bottom, right, top, candidates, context);
                foreach (int candidate in candidates) {
                    Fill fill = fills[candidate];
                    if (Before(fill.Order, fill.Phase, rule.Order, rule.Phase)) {
                        // Paint beneath the rule's centre line is its backdrop over that stretch. Translucent paint
                        // of a known colour tints it; translucent paint of unknown colour is left out.
                        if (!fill.Opaque && (fill.Color is null || fill.Alpha <= 0D)) continue;
                        double near = rule.Horizontal ? fill.Bottom : fill.Left, far = rule.Horizontal ? fill.Top : fill.Right;
                        double from = Math.Max(rule.Lo, rule.Horizontal ? fill.Left : fill.Bottom);
                        double to = Math.Min(rule.Hi, rule.Horizontal ? fill.Right : fill.Top);
                        if (rule.Position >= near && rule.Position <= far && to > from) under.Add((from, to, fill));
                    } else if (fill.Alpha > 0D && Before(rule.Order, rule.Phase, fill.Order, fill.Phase)) {
                        // Opaque paint over the whole thickness hides that stretch of the border; translucent paint
                        // fades it against its surroundings.
                        double near = rule.Horizontal ? fill.Bottom : fill.Left, far = rule.Horizontal ? fill.Top : fill.Right;
                        if (near <= rule.Position - rule.Half + 0.05D && far >= rule.Position + rule.Half - 0.05D) {
                            if (fill.Opaque) cuts.Add(rule.Horizontal ? (fill.Left, fill.Right) : (fill.Bottom, fill.Top));
                            else over.Add(rule.Horizontal ? (fill.Left, fill.Right, fill.Alpha) : (fill.Bottom, fill.Top, fill.Alpha));
                        }
                    }
                }
                // A later opaque stroke or bar along the same line covering the whole thickness paints this
                // stretch over, whatever its own colour: a white stroke over a black divider erases it.
                for (long key = LineKey(rule.Horizontal, rule.Position) - 2; key <= LineKey(rule.Horizontal, rule.Position) + 2; key++) {
                    if (!byLine.TryGetValue(key, out List<int>? sameLine)) continue;
                    foreach (int other in sameLine) {
                        context.ConsumeWork();
                        Rule cover = _rules[other];
                        if (!cover.Opaque || !Before(rule.Order, rule.Phase, cover.Order, cover.Phase) || cover.Horizontal != rule.Horizontal ||
                            Math.Abs(cover.Position - rule.Position) + rule.Half > cover.Half + 0.05D) continue;
                        cuts.Add((cover.Lo, cover.Hi));
                    }
                }
                // A border shows only where it stands out from what lies beneath it (white on a white page does not);
                // each stretch over a different backdrop is judged on its own.
                breaks.Clear();
                // Backdrops in paint order, so each stretch composites them from the page up.
                if (under.Count > 1) under.Sort(static (a, b) => Before(a.Fill.Order, a.Fill.Phase, b.Fill.Order, b.Fill.Phase) ? -1
                    : Before(b.Fill.Order, b.Fill.Phase, a.Fill.Order, a.Fill.Phase) ? 1 : 0);
                breaks.Add(rule.Lo);
                breaks.Add(rule.Hi);
                foreach (var stretch in under) { breaks.Add(stretch.From); breaks.Add(stretch.To); }
                foreach (var stretch in over) { breaks.Add(Math.Max(rule.Lo, stretch.From)); breaks.Add(Math.Min(rule.Hi, stretch.To)); }
                breaks.Sort();
                for (int stop = 0; stop + 1 < breaks.Count; stop++) {
                    // Each stretch compares every backdrop beneath the rule.
                    context.ConsumeWork(1 + under.Count + over.Count);
                    double from = breaks[stop], to = breaks[stop + 1];
                    if (to <= from) continue;
                    double middle = (from + to) / 2D;
                    OfficeColor? backdrop = OfficeColor.White;
                    foreach (var stretch in under) {
                        if (middle < stretch.From || middle > stretch.To) continue;
                        Fill paint = stretch.Fill;
                        backdrop = paint.Opaque ? paint.Color
                            : backdrop is { } below && paint.Color is { } tint ? Composite(tint, paint.Alpha, below) : null;
                    }
                    // Uniform paint at alpha a over both the border and its surroundings leaves (1 - a) of the
                    // difference between them, whatever its colour.
                    double shown = rule.Alpha;
                    foreach (var stretch in over) {
                        if (middle >= stretch.From && middle <= stretch.To) shown *= 1D - stretch.Alpha;
                    }
                    if (backdrop is { } colour && !Contrasts(rule.Color, shown, colour)) cuts.Add((from, to));
                }
                AddVisible(rule, cuts, result, context);
                if (result.Count > MaximumRules) {
                    context.SkippedTableBorders = true;
                    return Array.Empty<PdfTableRuling>();
                }
            }
            return result;

            (double X, double Y) ToFrame(double x, double y) =>
                context.ReadingFrame is null ? (x, y) : context.ReadingFrame.ToFrame(x, y);

            static bool AxisAligned(PdfImagePlacement image) {
                double tolerance = 1E-6 * Math.Max(Math.Max(Math.Abs(image.A), Math.Abs(image.B)), Math.Max(Math.Abs(image.C), Math.Abs(image.D)));
                return Math.Abs(image.B) <= tolerance && Math.Abs(image.C) <= tolerance ||
                    Math.Abs(image.A) <= tolerance && Math.Abs(image.D) <= tolerance;
            }
        }

        private static void AddVisible(Rule rule, List<(double From, double To)> cuts, List<PdfTableRuling> result,
            PdfUnderstandingPageContext context) {
            if (cuts.Count > 1) cuts.Sort(static (a, b) => a.From.CompareTo(b.From));
            double from = rule.Lo;
            foreach ((double cutFrom, double cutTo) in cuts) {
                context.ConsumeWork();
                if (cutTo <= from) continue;
                if (cutFrom >= rule.Hi) break;
                if (cutFrom - from >= MinimumRuleLength) Emit(from, cutFrom);
                from = Math.Max(from, cutTo);
            }
            if (rule.Hi - from >= MinimumRuleLength) Emit(from, rule.Hi);

            void Emit(double lo, double hi) => result.Add(rule.Horizontal
                ? new PdfTableRuling(lo, rule.Position, hi, rule.Position)
                : new PdfTableRuling(rule.Position, lo, rule.Position, hi));
        }

        private static long LineKey(bool horizontal, double position) =>
            (horizontal ? 1L << 40 : 0L) + (long)Math.Floor(position);

        // A translucent border is judged by how it looks over its backdrop: black at 1% opacity on white reads as white.
        // Translucent paint over what lies beneath it.
        private static OfficeColor Composite(OfficeColor paint, double alpha, OfficeColor below) {
            return new OfficeColor(Mix(paint.R, below.R), Mix(paint.G, below.G), Mix(paint.B, below.B));

            byte Mix(byte top, byte bottom) => (byte)Math.Round(bottom + (top - bottom) * alpha);
        }

        private static bool Contrasts(OfficeColor ink, double alpha, OfficeColor backdrop) =>
            Math.Abs(ink.R - backdrop.R) * alpha >= MinimumContrast || Math.Abs(ink.G - backdrop.G) * alpha >= MinimumContrast ||
            Math.Abs(ink.B - backdrop.B) * alpha >= MinimumContrast;

        private static bool Orthogonal(OfficePoint a, OfficePoint b) =>
            Math.Abs(a.X - b.X) <= TableDetector.RulingTolerance || Math.Abs(a.Y - b.Y) <= TableDetector.RulingTolerance;

        // Within one primitive the fill is painted before the stroke.
        private const int FillPhase = 0;
        private const int StrokePhase = 1;

        private static bool Before(double order, int phase, double otherOrder, int otherPhase) =>
            order < otherOrder || (order == otherOrder && phase < otherPhase);

        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Auto)]
        private readonly record struct Rule(bool Horizontal, double Position, double Lo, double Hi, double Half, double Order, int Phase, OfficeColor Color, double Alpha) {
            internal bool Opaque => Alpha >= 1D;
        }

        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Auto)]
        private readonly record struct Fill(double Left, double Bottom, double Right, double Top, double Order, int Phase, OfficeColor? Color, double Alpha) {
            internal bool Opaque => Alpha >= 1D;
        }

        /// <summary>
        /// A coarse uniform grid over the fills so each border checks only the paint near it. Every bucket lists its
        /// fills in ascending order as one slice of a shared array.
        /// </summary>
        private sealed class FillIndex : IDisposable {
            private readonly int[] _bucketStarts = new int[BucketsPerAxis * BucketsPerAxis + 1];
            private readonly int[] _entries;
            private readonly int[] _stamps;
            private readonly double _left, _bottom, _cellWidth, _cellHeight;
            private readonly int _fillCount;
            private int _stamp;

            internal FillIndex(List<Fill> fills, PdfUnderstandingPageContext context) {
                _fillCount = fills.Count;
                if (fills.Count == 0) { _cellWidth = _cellHeight = 1D; _entries = _stamps = Array.Empty<int>(); return; }
                _stamps = System.Buffers.ArrayPool<int>.Shared.Rent(fills.Count);
                Array.Clear(_stamps, 0, fills.Count);
                double left = double.MaxValue, bottom = double.MaxValue, right = double.MinValue, top = double.MinValue;
                foreach (Fill fill in fills) {
                    left = Math.Min(left, fill.Left); bottom = Math.Min(bottom, fill.Bottom);
                    right = Math.Max(right, fill.Right); top = Math.Max(top, fill.Top);
                }
                _left = left; _bottom = bottom;
                _cellWidth = Math.Max((right - left) / BucketsPerAxis, 1D);
                _cellHeight = Math.Max((top - bottom) / BucketsPerAxis, 1D);
                // Count each bucket's fills, then place them, so every bucket is one slice of a single array.
                int[] starts = _bucketStarts;
                for (int fillIndex = 0; fillIndex < fills.Count; fillIndex++) {
                    Fill fill = fills[fillIndex];
                    (int x0, int y0, int x1, int y1) = Cells(fill.Left, fill.Bottom, fill.Right, fill.Top);
                    for (int y = y0; y <= y1; y++) {
                        for (int x = x0; x <= x1; x++) {
                            context.ConsumeWork();
                            starts[y * BucketsPerAxis + x + 1]++;
                        }
                    }
                }
                for (int bucket = 1; bucket < starts.Length; bucket++) starts[bucket] += starts[bucket - 1];
                _entries = System.Buffers.ArrayPool<int>.Shared.Rent(Math.Max(1, starts[starts.Length - 1]));
                int[] next = System.Buffers.ArrayPool<int>.Shared.Rent(BucketsPerAxis * BucketsPerAxis);
                Array.Copy(starts, next, BucketsPerAxis * BucketsPerAxis);
                for (int fillIndex = 0; fillIndex < fills.Count; fillIndex++) {
                    Fill fill = fills[fillIndex];
                    (int x0, int y0, int x1, int y1) = Cells(fill.Left, fill.Bottom, fill.Right, fill.Top);
                    for (int y = y0; y <= y1; y++) {
                        for (int x = x0; x <= x1; x++) {
                            _entries[next[y * BucketsPerAxis + x]++] = fillIndex;
                        }
                    }
                }
                System.Buffers.ArrayPool<int>.Shared.Return(next);
            }

            public void Dispose() {
                if (_fillCount == 0) return;
                System.Buffers.ArrayPool<int>.Shared.Return(_entries);
                System.Buffers.ArrayPool<int>.Shared.Return(_stamps);
            }

            internal void Query(double left, double bottom, double right, double top, List<int> found, PdfUnderstandingPageContext context) {
                found.Clear();
                if (_fillCount == 0) return;
                _stamp++;
                (int x0, int y0, int x1, int y1) = Cells(left, bottom, right, top);
                for (int y = y0; y <= y1; y++) {
                    for (int x = x0; x <= x1; x++) {
                        int bucket = y * BucketsPerAxis + x;
                        // A fill that spans buckets is met in each of them.
                        int listed = _bucketStarts[bucket + 1] - _bucketStarts[bucket];
                        if (listed > 0) context.ConsumeWork(listed);
                        for (int entry = _bucketStarts[bucket]; entry < _bucketStarts[bucket + 1]; entry++) {
                            int fill = _entries[entry];
                            if (_stamps[fill] == _stamp) continue;
                            _stamps[fill] = _stamp;
                            found.Add(fill);
                        }
                    }
                }
            }

            private (int X0, int Y0, int X1, int Y1) Cells(double left, double bottom, double right, double top) =>
                (Cell(left, _left, _cellWidth), Cell(bottom, _bottom, _cellHeight),
                    Cell(right, _left, _cellWidth), Cell(top, _bottom, _cellHeight));

            private static int Cell(double value, double origin, double size) {
                double cell = Math.Floor((value - origin) / size);
                return cell < 0D ? 0 : cell >= BucketsPerAxis ? BucketsPerAxis - 1 : (int)cell;
            }
        }
    }
}
