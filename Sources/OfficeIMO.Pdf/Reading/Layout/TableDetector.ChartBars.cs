namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>
    /// Whether most of the table's text is the values over the bars of a chart: bars that stand on one line and end at
    /// different heights, each right below its value.
    /// </summary>
    internal static bool HoldsBarValues(PdfStructuredTable table, IReadOnlyList<PdfLogicalTableCellStyleAnalysis.FillRectangle> fills, PdfUnderstandingPageContext context) {
        const double tolerance = 0.75D;
        const int minimumBars = 3;
        if (table.Kind == "leaders" || fills.Count < minimumBars) return false;
        int runs = 0;
        var bars = new List<PdfLogicalTableCellStyleAnalysis.FillRectangle>();
        foreach (PdfTextSpan run in table.SourceRuns) {
            if (string.IsNullOrWhiteSpace(run.Text)) continue;
            runs++;
            if (!TryReadScaleValue(run.Text.Trim().TrimEnd('%'), out _)) continue;
            context.ConsumeWork(fills.Count);
            PdfVisualBounds text = context.Page.TransformBoundsToVisual(run.X, run.Y, run.X + run.Advance, run.Y + run.FontSize);
            double center = (text.Left + text.Right) / 2D;
            foreach (PdfLogicalTableCellStyleAnalysis.FillRectangle fill in fills) {
                double width = fill.Right - fill.Left;
                if (Math.Abs((fill.Left + fill.Right) / 2D - center) > width * 0.25D || fill.Top < text.Bottom - tolerance ||
                    fill.Top > text.Bottom + run.FontSize || fill.Bottom - fill.Top < tolerance || !IsVisible(fill)) continue;
                bars.Add(fill);
                break;
            }
        }
        if (bars.Count < minimumBars || bars.Count * 2 <= runs) return false;
        PdfLogicalTableCellStyleAnalysis.FillRectangle first = bars[0];
        return bars.All(bar => Math.Abs(bar.Bottom - first.Bottom) <= tolerance && Math.Abs(bar.Right - bar.Left - first.Right + first.Left) <= tolerance) &&
            bars.Any(bar => Math.Abs(bar.Top - first.Top) > tolerance);

        // White on the bare page only covers something, such as a value that was taken out.
        bool IsVisible(PdfLogicalTableCellStyleAnalysis.FillRectangle bar) {
            if (bar.Color is not { R: > 250, G: > 250, B: > 250 }) return true;
            context.ConsumeWork(fills.Count);
            return fills.Any(below => below.PaintOrder < bar.PaintOrder && below.Color != bar.Color && below.Contains(bar.Left, bar.Top) && below.Contains(bar.Right, bar.Bottom));
        }
    }
}
