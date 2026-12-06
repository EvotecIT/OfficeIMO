using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

internal sealed partial class ReportExcelTextLayout {
    internal ReportPage AdjustPage(ref long remainingWork, CancellationToken token, out Dictionary<int, double>? authoredRuleEdges) {
        authoredRuleEdges = null;
        if (_page.Items.Any(item => item is PlacedReportText { ContentPadding: > 0, Value.Length: > 0 })) {
            const string message = "Worksheet cells use Excel padding in place of the report's authored text padding.";
            if (_policy != OfficeConversionLossPolicy.Allow) throw ReportExcelExtensions.LayoutError(_name, message);
            Approximation("REPORT_XLSX_TEXT_PADDING", _name, message);
        }
        if (_policy != OfficeConversionLossPolicy.Allow) return _page;
        var numericRulePositions = new Dictionary<int, double>();
        var sourceClearance = ReportExcelPaintOrder.Validate(_page, _name, permitRuleClearance: true, ref remainingWork, token,
            numericRulePositions: numericRulePositions);
        ReportExcelPaintOrder.ValidateCellFills(_page, _name, ref remainingWork, token);
        var items = _page.Items.ToArray();
        var boxes = new List<TextBox>();
        for (int i = 0; i < items.Length; i++) {
            token.ThrowIfCancellationRequested();
            ReportExcelPageGrid.ValidateItemBounds(items[i], _page, _name);
            if (items[i] is PlacedReportText text) {
                var edges = ReportExcelPageGrid.GetEdges(text.Rectangle);
                if (edges.Left < edges.Right && edges.Top < edges.Bottom) boxes.Add(new TextBox(i, text, edges));
            }
        }

        // Convert the half-open pixel/row edges to inclusive intervals for the common overlap sweep.
        if (ReportExcelPageGrid.HasOverlap(boxes.Select(box => box.Edges with {
            Left = box.Edges.Left + 1, Top = box.Edges.Top + 1
        }), token)) {
            TrimOverlaps(boxes, ref remainingWork, token);
        }

        foreach (var box in boxes) {
            token.ThrowIfCancellationRequested();
            if (ReferenceEquals(items[box.Index], box.Item)) continue;
            var original = (PlacedReportText)items[box.Index];
            if (original.Appearance.FontFamily != box.Item.Appearance.FontFamily) {
                RecordFontSubstitution(original.Appearance.FontFamily, box.Item.Appearance.FontFamily, ItemLocation(box.Index));
            }
            if (box.Item.FontSize != original.FontSize) RecordSmallerFont(original.FontSize, box.Item.FontSize, ItemLocation(box.Index));
            items[box.Index] = box.Item;
            if (box.Item.Rectangle != original.Rectangle) {
                Approximation("REPORT_XLSX_TEXT_REGION", ItemLocation(box.Index),
                    "The text box uses a smaller cell range to keep neighboring values separately editable.");
            }
        }

        foreach (var position in numericRulePositions) {
            token.ThrowIfCancellationRequested();
            int index = position.Key;
            var rule = (PlacedReportRule)items[index];
            items[index] = rule with { Rectangle = rule.Rectangle with { Top = position.Value } };
        }
        foreach (var position in numericRulePositions) {
            int index = position.Key;
            string location = ItemLocation(index);
            ReportExcelPaintOrder.ValidateNumericRuleMove(_page.Items, items, index, location, ref remainingWork, token);
            string points = (_page.Items[index].Rectangle.Top - position.Value)
                .ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
            Approximation("REPORT_XLSX_RULE_POSITION", location,
                $"The worksheet rule moves up {points} pt to preserve the editable number and the full stroke.");
        }

        var adjusted = new List<PlacedReportItem>(items.Length);
        int drawingCount = items.Count(item => item is PlacedReportImage or PlacedReportRule);
        for (int i = 0; i < items.Length; i++) {
            token.ThrowIfCancellationRequested();
            if (items[i] is PlacedReportText { Appearance.Shadow: true } shadow) {
                drawingCount += 2;
                Spend(ref remainingWork, 2L * drawingCount);
                WriteShadow(adjusted, shadow, i);
            } else {
                if (sourceClearance?.ContainsKey(i) == true) {
                    var source = _page.Items[i].Rectangle;
                    authoredRuleEdges ??= new Dictionary<int, double>();
                    authoredRuleEdges.Add(adjusted.Count, source.Top + source.Height);
                }
                adjusted.Add(items[i]);
            }
        }
        return _page with { Items = adjusted };
    }

    private void TrimOverlaps(List<TextBox> boxes, ref long remainingWork, CancellationToken token) {
        var active = new List<TextBox>();
        foreach (var box in boxes.OrderBy(item => item.Edges.Top)) {
            token.ThrowIfCancellationRequested();
            for (int index = active.Count - 1; index >= 0; index--) {
                token.ThrowIfCancellationRequested();
                Spend(ref remainingWork, 1);
                var previous = active[index];
                if (previous.Edges.Bottom <= box.Edges.Top) {
                    active.RemoveAt(index);
                    continue;
                }
                var left = previous.Edges.Left < box.Edges.Left ? previous : box;
                var right = ReferenceEquals(left, previous) ? box : previous;
                if (TrySeparateOpposingAnchors(previous, box, allowSmallerFont: false, ref remainingWork)) continue;
                TryTrimEmptyRightEdge(left, right.Edges.Left, ref remainingWork);
                if (left.Edges.Right > right.Edges.Left) {
                    TryTrimEmptyBottomEdge(previous, box.Edges.Top, ref remainingWork);
                }
                if (previous.Edges.Bottom > box.Edges.Top && left.Edges.Right > right.Edges.Left) {
                    TrySeparateOpposingAnchors(previous, box, allowSmallerFont: true, ref remainingWork);
                }
            }
            active.Add(box);
        }
    }

    private bool TrySeparateOpposingAnchors(TextBox first, TextBox second, bool allowSmallerFont, ref long remainingWork) {
        var (left, right) = first.Item.Alignment == ReportTextAlignment.Left && HasRightAnchor(second.Item)
            ? (first, second) : (second, first);
        if (left.Item.Alignment != ReportTextAlignment.Left || !HasRightAnchor(right.Item)
            || HasPaintedBoundary(left.Item) || HasPaintedBoundary(right.Item)
            || left.Edges.Right <= right.Edges.Left || right.Edges.Right <= left.Edges.Left) return false;

        if (MeasureOpposingAnchor(left, ref remainingWork) is not { } leftFont
            || MeasureOpposingAnchor(right, ref remainingWork) is not { } rightFont) return false;

        int leftNeeded = Math.Max(1, ReportExcelPageGrid.ColumnPixelsRequired(leftFont.Fit.Width));
        int rightNeeded = Math.Max(1, ReportExcelPageGrid.ColumnPixelsRequired(rightFont.Fit.Width));
        int limit = right.Edges.Right - rightNeeded;
        if (limit <= left.Edges.Left || limit < right.Edges.Left) return false;

        // Keep the left and right text anchors where they were authored. Only their inner edges can move.
        int split = Math.Min(limit, Math.Max(right.Edges.Left, left.Edges.Left + leftNeeded));
        var leftEdges = left.Edges with { Right = Math.Min(left.Edges.Right, split) };
        var rightEdges = right.Edges with { Left = split };
        var leftBounds = ReportExcelPageGrid.Snap(left.Item.Rectangle) with {
            Width = ReportExcelPageGrid.ColumnPoint(leftEdges.Right - leftEdges.Left)
        };
        var rightBounds = ReportExcelPageGrid.Snap(right.Item.Rectangle) with {
            Width = ReportExcelPageGrid.ColumnPoint(rightEdges.Right - rightEdges.Left)
        };
        if (!rightFont.Fit.Fits(rightBounds)) return false;
        var leading = left.Item with { Appearance = left.Item.Appearance with { FontFamily = leftFont.Family } };
        double fontSize = leading.FontSize;
        if (!leftFont.Fit.Fits(leftBounds)) {
            if (!allowSmallerFont || !TryFitSmaller(WithPreparedWrap(leading), leftBounds, ItemLocation(left.Index),
                ref remainingWork, out fontSize, leftFont.InstalledFace)) return false;
        }

        var trailing = right.Item;
        double newLeft = ReportExcelPageGrid.ColumnPoint(rightEdges.Left);
        left.Item = leading with {
            FontSize = fontSize,
            Rectangle = leftEdges.Right == left.Edges.Right ? leading.Rectangle
                : leading.Rectangle with { Width = ReportExcelPageGrid.ColumnPoint(leftEdges.Right) - leading.Rectangle.Left }
        };
        right.Item = trailing with {
            Appearance = trailing.Appearance with { FontFamily = rightFont.Family },
            Rectangle = rightEdges.Left == right.Edges.Left ? trailing.Rectangle
                : trailing.Rectangle with { Left = newLeft, Width = trailing.Rectangle.Left + trailing.Rectangle.Width - newLeft }
        };
        left.Edges = leftEdges;
        right.Edges = rightEdges;
        left.FitChecked = false;
        right.FitChecked = false;
        return true;

        static bool HasRightAnchor(PlacedReportText item) =>
            item.Alignment == ReportTextAlignment.Right || item.Value.Length == 0;
    }

    private TrimFont? MeasureOpposingAnchor(TextBox box, ref long remainingWork) {
        var item = box.Item;
        if (item.Value.Length == 0) {
            // Excel writes the URL as the displayed cell value when hyperlink text is empty.
            return item.Hyperlink is null ? new TrimFont(item.Appearance.FontFamily, default, null) : null;
        }
        if (_page.UseStandardFontMetrics && item.Appearance.FontFamily is "Tahoma" or "MS Shell Dlg") {
            item = item with { Appearance = item.Appearance with { FontFamily = "Arial" } };
        }
        return MeasureTrimCandidate(WithPreparedWrap(item), ItemLocation(box.Index), ref remainingWork);
    }

    private static PlacedReportText WithPreparedWrap(PlacedReportText item) =>
        item.WrappedText is { } wrapped ? item with { Value = wrapped } : item;

    private void TryTrimEmptyRightEdge(TextBox box, int nextLeft, ref long remainingWork) {
        var edges = box.Edges;
        if (nextLeft <= edges.Left || nextLeft >= edges.Right) return;
        var item = box.Item;
        if (item.Alignment != ReportTextAlignment.Left || HasPaintedBoundary(item)) return;

        var reduced = ReportExcelPageGrid.Snap(item.Rectangle) with { Width = ReportExcelPageGrid.ColumnPoint(nextLeft - edges.Left) };
        if (item.Value.Length != 0) {
            if (!box.FitChecked) {
                box.TrimFont = MeasureTrimCandidate(item, ItemLocation(box.Index), ref remainingWork);
                box.FitChecked = true;
            }
            if (box.TrimFont is not { } font) return;
            item = item with { Appearance = item.Appearance with { FontFamily = font.Family } };
            if (!font.Fit.Fits(reduced)) {
                if (!TryFitSmaller(item, reduced, ItemLocation(box.Index), ref remainingWork, out double size, font.InstalledFace)) return;
                item = item with { FontSize = size };
            }
        }
        box.Item = item with { Rectangle = item.Rectangle with { Width = ReportExcelPageGrid.ColumnPoint(nextLeft) - item.Rectangle.Left } };
        box.Edges = edges with { Right = nextLeft };
    }

    private void TryTrimEmptyBottomEdge(TextBox box, int nextTop, ref long remainingWork) {
        var edges = box.Edges;
        var item = box.Item;
        if (nextTop <= edges.Top || nextTop >= edges.Bottom || HasPaintedBoundary(item)) return;

        double height = ReportExcelPageGrid.RowPoint(nextTop - edges.Top);
        if (item.Value.Length != 0) {
            var displayed = WithPreparedWrap(item);
            if (MeasureTrimCandidate(displayed, ItemLocation(box.Index), ref remainingWork, useWorksheetLineHeight: true) is not { } font ||
                font.Fit.Height > height + FitTolerance) return;
            // FitCell validates the unchanged width before writing.
            item = item with { Appearance = item.Appearance with { FontFamily = font.Family } };
        }

        box.Item = item with { Rectangle = item.Rectangle with { Height = ReportExcelPageGrid.RowPoint(nextTop) - item.Rectangle.Top } };
        box.Edges = edges with { Bottom = nextTop };
    }

    internal static bool HasPaintedBoundary(PlacedReportText item) =>
        item.Appearance is { Frame: true } or { Shadow: true } or { BackgroundRgb: not null } ||
        item.Decoration.Top != ReportLineStyle.None || item.Decoration.Bottom != ReportLineStyle.None;

    private TrimFont? MeasureTrimCandidate(PlacedReportText text, string location, ref long remainingWork,
        bool useWorksheetLineHeight = false) {
        if (ResolveAdjustmentFont(text, ref remainingWork) is not { } font) return null;
        text = text with { Appearance = text.Appearance with { FontFamily = font.Family } };
        Spend(ref remainingWork, text.Value.Length);
        var fit = Measure(text, text.FontSize, location, ref remainingWork, useStandardWidths: font.Face is null, font.Face, useWorksheetLineHeight);
        return new TrimFont(font.Family, fit, font.Face);
    }

    private void WriteShadow(List<PlacedReportItem> output, PlacedReportText text, int index) {
        if (!text.Appearance.Frame && text.Appearance.BackgroundRgb is null) {
            throw ReportExcelExtensions.LayoutError(ItemLocation(index), "A shadow under an unfilled textbox has no qualified worksheet representation.");
        }
        var bounds = ReportExcelPageGrid.Snap(text.Rectangle);
        double thickness = text.Appearance.ShadowOffset;
        if (bounds.Width <= thickness || bounds.Height <= thickness ||
            bounds.Left + bounds.Width + thickness > _page.Width + .001 ||
            bounds.Top + bounds.Height + thickness > _page.Height + .001) {
            throw ReportExcelExtensions.LayoutError(ItemLocation(index), "The textbox shadow lies outside the available worksheet area.");
        }

        output.Add(text with { Appearance = text.Appearance with { Shadow = false, BackgroundRgb = text.Appearance.BackgroundRgb ?? 0xffffff } });
        output.Add(new PlacedReportRule(new ReportRectangle(bounds.Left + thickness, bounds.Top + bounds.Height + thickness / 2,
            bounds.Width - thickness, 0), thickness));
        output.Add(new PlacedReportRule(new ReportRectangle(bounds.Left + bounds.Width + thickness / 2, bounds.Top + thickness,
            0, bounds.Height), thickness));
        Approximation("REPORT_XLSX_TEXT_SHADOW", ItemLocation(index), "The visible bottom and right edges of the textbox shadow were written as worksheet drawings.");
    }

    private string ItemLocation(int index) => FormattableString.Invariant($"{_name}, item {index + 1}");

    private sealed class TextBox(int index, PlacedReportText item, ReportExcelPageGrid.CellRectangle edges) {
        internal int Index { get; } = index;
        internal PlacedReportText Item { get; set; } = item;
        internal ReportExcelPageGrid.CellRectangle Edges { get; set; } = edges;
        internal bool FitChecked { get; set; }
        internal TrimFont? TrimFont { get; set; }
    }

    private readonly record struct TrimFont(string? Family, TextFit Fit, OfficeTrueTypeFont? InstalledFace);
}
