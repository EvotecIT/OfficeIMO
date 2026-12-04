using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

internal sealed partial class ReportExcelTextLayout {
    internal ReportPage AdjustPage(ref long remainingWork, CancellationToken token) {
        if (_page.Items.Any(item => item is PlacedReportText { ContentPadding: > 0, Value.Length: > 0 })) {
            const string message = "Worksheet cells use Excel padding in place of the report's authored text padding.";
            if (_policy != OfficeConversionLossPolicy.Allow) throw ReportExcelExtensions.LayoutError(_name, message);
            Approximation("REPORT_XLSX_TEXT_PADDING", _name, message);
        }
        if (_policy != OfficeConversionLossPolicy.Allow) return _page;
        // An adjustment cannot turn an already unrepresentable source paint order into an accepted layout.
        ReportExcelPaintOrder.Validate(_page, _name, token);
        ReportExcelPaintOrder.ValidateSectionBackgrounds(_page, _name, ref remainingWork, token);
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
            Approximation("REPORT_XLSX_TEXT_REGION", ItemLocation(box.Index),
                "The left-aligned text box was shortened to keep its value and the neighboring value in separate cells.");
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
                TryTrimEmptyRightEdge(left, right.Edges.Left, ref remainingWork);
            }
            active.Add(box);
        }
    }

    private void TryTrimEmptyRightEdge(TextBox box, int nextLeft, ref long remainingWork) {
        var edges = box.Edges;
        if (nextLeft <= edges.Left || nextLeft >= edges.Right) return;
        var item = box.Item;
        if (item.Alignment != ReportTextAlignment.Left ||
            item.Appearance is { Frame: true } or { Shadow: true } or { BackgroundRgb: not null } ||
            item.Decoration.Top != ReportLineStyle.None || item.Decoration.Bottom != ReportLineStyle.None) return;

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

    private TrimFont? MeasureTrimCandidate(PlacedReportText text, string location, ref long remainingWork) {
        if (ResolveAdjustmentFont(text, ref remainingWork) is not { } font) return null;
        text = text with { Appearance = text.Appearance with { FontFamily = font.Family } };
        Spend(ref remainingWork, text.Value.Length);
        var fit = Measure(text, text.FontSize, location, useStandardWidths: font.Face is null, font.Face);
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
