using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

internal static class ReportExcelPaintOrder {
    private const double GeometryTolerance = .001;
    private const double MaximumNumericRuleShift = 3;
    private const double WorksheetThinBorderRadius = .5;

    internal static void ValidateCellFills(ReportPage page, string location, ref long remainingWork, CancellationToken token) {
        for (int index = 0; index < page.Items.Count; index++) {
            token.ThrowIfCancellationRequested();
            if (page.Items[index] is not PlacedReportFilledBox box) continue;
            ReportExcelExtensions.SpendLayoutWork(ref remainingWork, page.Items.Count, location);
            bool filled = box.FillRgb.HasValue;
            var sourceFill = PaintBounds.From(box.Rectangle);
            var cellFill = PaintBounds.FromGrid(box.Rectangle);
            double strokeRadius = (box.Stroke?.Thickness ?? 0) / 2;
            var sourceOutline = sourceFill.Expand(strokeRadius);
            var snappedFill = PaintBounds.From(ReportExcelPageGrid.Snap(box.Rectangle));
            var snappedOutline = snappedFill.Expand(box.Stroke is null ? 0 : WorksheetThinBorderRadius);
            for (int peerIndex = 0; peerIndex < page.Items.Count; peerIndex++) {
                token.ThrowIfCancellationRequested();
                var peer = page.Items[peerIndex];
                if (peer is PlacedReportText text) {
                    var sourceText = PaintBounds.From(text.Rectangle);
                    var cellText = PaintBounds.FromGrid(text.Rectangle);
                    if (filled && (sourceOutline.Intersects(sourceText, GeometryTolerance) || cellFill.Intersects(cellText))
                        && (peerIndex < index || !sourceFill.Contains(sourceText, GeometryTolerance) || !cellFill.Contains(cellText))) {
                        throw ReportExcelExtensions.LayoutError(location,
                            "A positioned fill covers previously painted text or crosses an editable cell range.");
                    }
                    if (!filled && strokeRadius > 0 && TouchesOutline(sourceText, cellText, gridTolerance: 0)) {
                        throw ReportExcelExtensions.LayoutError(location, "A positioned outline crosses an editable cell range.");
                    }
                    if (strokeRadius > 0 && peerIndex > index && (text.Appearance is { BackgroundRgb: not null } or { Frame: true }
                        || text.Decoration.Top != ReportLineStyle.None || text.Decoration.Bottom != ReportLineStyle.None)
                        && TouchesOutline(sourceText, cellText)) {
                        throw ReportExcelExtensions.LayoutError(location, "An editable text style would cover or replace part of the box outline.");
                    }
                } else if (peerIndex < index && peer is (PlacedReportImage or PlacedReportRule)) {
                    var drawing = PaintBounds.From(peer.Rectangle, peer is PlacedReportRule rule ? rule.Thickness / 2 : 0);
                    if (filled && (sourceOutline.Intersects(drawing, GeometryTolerance) || snappedOutline.Intersects(drawing, GeometryTolerance))) {
                        throw ReportExcelExtensions.LayoutError(location, "A positioned fill would move behind a drawing it covers.");
                    }
                    if (!filled && strokeRadius > 0 && (TouchesPerimeter(sourceOutline, sourceFill.Expand(-strokeRadius), drawing, null, GeometryTolerance)
                        || TouchesPerimeter(snappedOutline, snappedFill.Expand(-WorksheetThinBorderRadius), drawing, null, GeometryTolerance))) {
                        throw ReportExcelExtensions.LayoutError(location, "A positioned outline would move behind a drawing it crosses.");
                    }
                } else if (strokeRadius > 0 && peerIndex > index && peer is PlacedReportFilledBox later) {
                    var laterSource = PaintBounds.From(later.Rectangle);
                    var laterCells = PaintBounds.FromGrid(later.Rectangle);
                    double laterRadius = (later.Stroke?.Thickness ?? 0) / 2;
                    if (TouchesOutline(laterSource.Expand(laterRadius), laterCells,
                        later.FillRgb.HasValue ? null : laterSource.Expand(-laterRadius),
                        later.FillRgb.HasValue ? null : laterCells.Expand(-1))) {
                        throw ReportExcelExtensions.LayoutError(location, "A later box would cover or replace part of the box outline.");
                    }
                }
            }

            bool TouchesOutline(PaintBounds source, PaintBounds cell, PaintBounds? sourceInterior = null, PaintBounds? cellInterior = null,
                double gridTolerance = -GeometryTolerance) =>
                TouchesPerimeter(sourceOutline, sourceFill.Expand(-strokeRadius), source, sourceInterior, GeometryTolerance)
                || TouchesPerimeter(cellFill, cellFill.Expand(-1), cell, cellInterior, gridTolerance);
        }
    }

    private static bool TouchesPerimeter(PaintBounds outside, PaintBounds inside, PaintBounds peer,
        PaintBounds? peerInterior, double tolerance) {
        if (!outside.Intersects(peer, tolerance)) return false;
        var overlap = new PaintBounds(Math.Max(outside.Left, peer.Left), Math.Max(outside.Top, peer.Top),
            Math.Min(outside.Right, peer.Right), Math.Min(outside.Bottom, peer.Bottom));
        return !inside.Contains(overlap) && peerInterior?.Contains(overlap) != true;
    }

    internal static Dictionary<int, double>? Validate(ReportPage page, string location, bool permitRuleClearance,
        ref long remainingWork, CancellationToken token, IReadOnlyDictionary<int, double>? authoredRuleEdges = null,
        Dictionary<int, double>? numericRulePositions = null) {
        int firstDrawing = 0;
        while (firstDrawing < page.Items.Count && page.Items[firstDrawing] is PlacedReportText) firstDrawing++;
        if (firstDrawing == page.Items.Count) return null;

        var textRegions = new List<TextRegion>();
        for (int i = firstDrawing + 1; i < page.Items.Count; i++) {
            token.ThrowIfCancellationRequested();
            if (page.Items[i] is not PlacedReportText text) continue;
            if (text.Value.Length == 0 && text.Appearance is { BackgroundRgb: null, Frame: false, Shadow: false }
                && text.Decoration is { Top: ReportLineStyle.None, Bottom: ReportLineStyle.None }) continue;

            var original = PaintBounds.From(text.Rectangle);
            var worksheet = PaintBounds.From(ReportExcelPageGrid.Snap(text.Rectangle));
            double? ruleEdge = null;
            if (permitRuleClearance && CanReserveRuleClearance(text)) {
                ruleEdge = authoredRuleEdges is null ? original.Bottom
                    : authoredRuleEdges.TryGetValue(i, out double authored) ? authored : null;
            }
            bool protectNumericCell = numericRulePositions is not null && CanClearNumericRule(text);
            textRegions.Add(new TextRegion(i, PaintBounds.Union(original, worksheet), ruleEdge, protectNumericCell));
        }
        if (textRegions.Count == 0) return null;

        Dictionary<int, double>? clearance = null;
        var index = new TextRegionNode(textRegions, 0, textRegions.Count);
        for (int i = firstDrawing; i < textRegions[textRegions.Count - 1].ItemIndex; i++) {
            token.ThrowIfCancellationRequested();
            var item = page.Items[i];
            if (item is not (PlacedReportImage or PlacedReportRule)) continue;
            var rule = item as PlacedReportRule;
            var bounds = PaintBounds.From(item.Rectangle, (rule?.Thickness ?? 0) / 2);
            if (index.IntersectsLaterText(textRegions, bounds, i, ReserveClearance, location, ref remainingWork, token)) {
                throw ReportExcelExtensions.LayoutError(location,
                    "A floating drawing would cover a textbox that is painted in front of it in the report.");
            }

            bool ReserveClearance(TextRegion region) {
                if (rule is not { Rectangle.Height: 0, Thickness: > 0 }) return false;
                if (region.RuleEdge is double edge && Math.Abs(rule.Rectangle.Top - edge) <= GeometryTolerance) {
                    clearance ??= new Dictionary<int, double>();
                    if (!clearance.TryGetValue(region.ItemIndex, out double earlier) || bounds.Top < earlier) {
                        clearance[region.ItemIndex] = bounds.Top;
                    }
                    return true;
                }
                if (numericRulePositions is null || !region.ProtectNumericCell || rule.Rectangle.Top < region.Bounds.Top) return false;
                double proposedTop = region.Bounds.Top - rule.Thickness / 2;
                if (proposedTop < rule.Thickness / 2 || rule.Rectangle.Top - proposedTop > MaximumNumericRuleShift) return false;
                if (!numericRulePositions.TryGetValue(i, out double current) || proposedTop < current) numericRulePositions[i] = proposedTop;
                return true;
            }
        }
        return clearance;
    }

    private static bool CanReserveRuleClearance(PlacedReportText text) =>
        (text.ScalarValue is null or string || IsEditableNumber(text)) && CanAdjustPlainCell(text);

    private static bool CanClearNumericRule(PlacedReportText text) =>
        text.Alignment == ReportTextAlignment.Right && IsEditableNumber(text) && CanAdjustPlainCell(text);

    private static bool IsEditableNumber(PlacedReportText text) =>
        text.Value.Length != 0 && !text.HasDisplayOverride &&
        text.ScalarValue is int or short or long or byte or float or double or decimal
        && ReportExcelExtensions.CanWriteExcelNumber(text.ScalarValue);

    private static bool CanAdjustPlainCell(PlacedReportText text) =>
        !ReportExcelTextLayout.HasPaintedBoundary(text) && !text.Decoration.Underline && text.ContentPadding == 0
        && text.Alignment != ReportTextAlignment.Justify && text.Hyperlink is null && text.StyledRuns is null
        && text.WrappedText is null
        && !text.UsesInlineTabs && text.Value.IndexOfAny(['\r', '\n', '\t']) < 0;

    internal static void ValidateNumericRuleMove(IReadOnlyList<PlacedReportItem> authored,
        IReadOnlyList<PlacedReportItem> adjusted, int index, string location, ref long remainingWork, CancellationToken token) {
        var original = DrawingBounds(authored[index]);
        var moved = DrawingBounds(adjusted[index]);
        ReportExcelExtensions.SpendLayoutWork(ref remainingWork, adjusted.Count, location);
        for (int i = 0; i < adjusted.Count; i++) {
            token.ThrowIfCancellationRequested();
            if (i == index) continue;
            bool crosses = adjusted[i] switch {
                PlacedReportText text => moved.Intersects(CellPaintBounds(text), GeometryTolerance),
                PlacedReportFilledBox box => CrossesBox(box, original, moved),
                var drawing => moved.Intersects(DrawingBounds(drawing), GeometryTolerance)
                    && !original.Intersects(DrawingBounds(authored[i]), GeometryTolerance)
            };
            if (crosses) {
                throw ReportExcelExtensions.LayoutError(location, "Moving the rule above the numeric cell would cross another positioned item.");
            }
        }
    }

    private static PaintBounds DrawingBounds(PlacedReportItem item) =>
        PaintBounds.From(item.Rectangle, item is PlacedReportRule rule ? rule.Thickness / 2 : 0);

    private static PaintBounds CellPaintBounds(PlacedReportText text) {
        double frame = text.Appearance.Frame ? WorksheetThinBorderRadius : 0;
        var cell = PaintBounds.Union(PaintBounds.From(text.Rectangle), PaintBounds.From(ReportExcelPageGrid.Snap(text.Rectangle)));
        return new PaintBounds(cell.Left - frame, cell.Top - HorizontalBorderRadius(text.Decoration.Top),
            cell.Right + frame, cell.Bottom + HorizontalBorderRadius(text.Decoration.Bottom)).Expand(text.Appearance.ShadowOffset);

        double HorizontalBorderRadius(ReportLineStyle style) => style switch {
            ReportLineStyle.Double => 1,
            ReportLineStyle.Single => WorksheetThinBorderRadius,
            _ => frame
        };
    }

    private static bool CrossesBox(PlacedReportFilledBox box, PaintBounds original, PaintBounds moved) {
        var source = PaintBounds.From(box.Rectangle);
        var worksheet = PaintBounds.From(ReportExcelPageGrid.Snap(box.Rectangle));
        return box.Stroke is { Thickness: > 0 } stroke
                && (TouchesOutline(source, stroke.Thickness / 2) || TouchesOutline(worksheet, WorksheetThinBorderRadius))
            || box.FillRgb.HasValue && (EntersFill(source) || EntersFill(worksheet));

        bool TouchesOutline(PaintBounds bounds, double radius) =>
            TouchesPerimeter(bounds.Expand(radius), bounds.Expand(-radius), moved, null, GeometryTolerance);

        bool EntersFill(PaintBounds bounds) => moved.Intersects(bounds, GeometryTolerance) && !original.Intersects(bounds, GeometryTolerance);
    }

    private readonly record struct TextRegion(int ItemIndex, PaintBounds Bounds, double? RuleEdge, bool ProtectNumericCell);

    // Consecutive text items in the page are usually in the same or neighboring bands.
    // Bounding those batches also avoids testing every preceding drawing against every later textbox.
    private sealed class TextRegionNode {
        private readonly int _start;
        private readonly int _end;
        private readonly PaintBounds _bounds;
        private readonly TextRegionNode? _first;
        private readonly TextRegionNode? _second;

        internal TextRegionNode(IReadOnlyList<TextRegion> regions, int start, int end) {
            _start = start;
            _end = end;
            if (end - start <= 16) {
                _bounds = regions[start].Bounds;
                for (int i = start + 1; i < end; i++) _bounds = PaintBounds.Union(_bounds, regions[i].Bounds);
            } else {
                int middle = start + (end - start) / 2;
                _first = new TextRegionNode(regions, start, middle);
                _second = new TextRegionNode(regions, middle, end);
                _bounds = PaintBounds.Union(_first._bounds, _second._bounds);
            }
        }

        internal bool IntersectsLaterText(IReadOnlyList<TextRegion> regions, PaintBounds drawing, int itemIndex,
            Func<TextRegion, bool> reserveClearance, string location, ref long remainingWork, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            ReportExcelExtensions.SpendLayoutWork(ref remainingWork, 1, location);
            if (regions[_end - 1].ItemIndex <= itemIndex || !_bounds.Intersects(drawing)) return false;
            if (_first is not null) {
                return _first.IntersectsLaterText(regions, drawing, itemIndex, reserveClearance, location, ref remainingWork, token)
                    || _second!.IntersectsLaterText(regions, drawing, itemIndex, reserveClearance, location, ref remainingWork, token);
            }
            for (int i = _start; i < _end; i++) {
                ReportExcelExtensions.SpendLayoutWork(ref remainingWork, 1, location);
                var region = regions[i];
                if (region.ItemIndex > itemIndex && region.Bounds.Intersects(drawing) && !reserveClearance(region)) return true;
            }
            return false;
        }
    }

    private readonly record struct PaintBounds(double Left, double Top, double Right, double Bottom) {
        internal static PaintBounds From(ReportRectangle rectangle, double strokeRadius = 0) {
            double horizontal = rectangle.Width == 0 ? strokeRadius : 0;
            double vertical = rectangle.Height == 0 ? strokeRadius : 0;
            return new PaintBounds(rectangle.Left - horizontal, rectangle.Top - vertical,
                rectangle.Left + rectangle.Width + horizontal, rectangle.Top + rectangle.Height + vertical);
        }

        internal static PaintBounds Union(PaintBounds a, PaintBounds b) =>
            new(Math.Min(a.Left, b.Left), Math.Min(a.Top, b.Top), Math.Max(a.Right, b.Right), Math.Max(a.Bottom, b.Bottom));

        internal static PaintBounds FromGrid(ReportRectangle rectangle) {
            var edges = ReportExcelPageGrid.GetEdges(rectangle);
            return new PaintBounds(edges.Left, edges.Top, edges.Right, edges.Bottom);
        }

        internal PaintBounds Expand(double amount) => new(Left - amount, Top - amount, Right + amount, Bottom + amount);

        internal bool Intersects(PaintBounds other, double tolerance = 0) =>
            Left + tolerance < other.Right && other.Left + tolerance < Right
            && Top + tolerance < other.Bottom && other.Top + tolerance < Bottom;

        internal bool Contains(PaintBounds other, double tolerance = 0) =>
            Left - tolerance <= other.Left && other.Right <= Right + tolerance
            && Top - tolerance <= other.Top && other.Bottom <= Bottom + tolerance;
    }
}
