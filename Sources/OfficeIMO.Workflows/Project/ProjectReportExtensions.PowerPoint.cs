using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows;

public static partial class ProjectReportExtensions {
    private static void AddTableSlides(PowerPointDocument presentation, ProjectView view, TablePart part, OfficeRasterCanvas measurement, CancellationToken token) {
        double width = view.PageWidth.ToPoints() - 2 * view.PageMargin.ToPoints();
        double availableHeight = view.PageHeight.ToPoints() - 2 * view.PageMargin.ToPoints() - 85;
        var weights = ColumnWeights(part.Headers);
        var widths = weights.Select(w => width * w / weights.Sum()).ToArray();
        double MeasureRow(string[] values, bool bold) {
            double height = 26;
            for (int c = 0; c < values.Length; c++) {
                token.ThrowIfCancellationRequested();
                var layout = OfficeTextLayoutEngine.LayoutTextBlock(values[c], 12, Math.Max(1, widths[c] - 18), availableHeight - 12,
                    1.5, 12, (text, size) => measurement.MeasureText(text, size, "Arial", bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular), true);
                if (layout.Clipped) throw new InvalidOperationException("An editable PowerPoint table cell cannot fit on a slide. Use a wider page or export the complete table to Word or Excel.");
                height = Math.Max(height, layout.Height + 12);
            }
            return height;
        }
        double headerHeight = MeasureRow(part.Headers, true);
        var heights = part.Rows.Select(row => MeasureRow(row, false)).ToArray();
        foreach (var page in OfficeTablePagination.Paginate(heights, availableHeight, headerHeight, view.MaxPages, token)) {
            token.ThrowIfCancellationRequested();
            if (presentation.Slides.Count >= view.MaxPages) throw new OfficeLimitExceededException(OfficeLimitOwners.Project, "MaxPages", view.MaxPages, message: "Editable presentation exceeds MaxPages.");
            int start = page.RowOffset, count = page.RowCount; double height = page.Height;
            var slide = presentation.AddSlide();
            var title = slide.AddTextBox(view.Title,global::OfficeIMO.OfficeLength.Points(view.PageMargin.ToPoints()),global::OfficeIMO.OfficeLength.Points(view.PageMargin.ToPoints()),global::OfficeIMO.OfficeLength.Points(width),global::OfficeIMO.OfficeLength.Points(32));
            title.FontFamily = "Arial"; title.FontSize = global::OfficeIMO.OfficeLength.Points(22); title.Color = OfficeIMO.OfficeColor.Parse("183047");
            var subtitle = slide.AddTextBox(part.Title + (start > 0 ? " (continued)" : ""),global::OfficeIMO.OfficeLength.Points(view.PageMargin.ToPoints()),global::OfficeIMO.OfficeLength.Points(view.PageMargin.ToPoints() + 36),global::OfficeIMO.OfficeLength.Points(width),global::OfficeIMO.OfficeLength.Points(25));
            subtitle.FontFamily = "Arial"; subtitle.FontSize = global::OfficeIMO.OfficeLength.Points(13); subtitle.Color = OfficeIMO.OfficeColor.Parse("64748B");
            var table = slide.AddTable(count + 1,part.Headers.Length);
            table.Left= OfficeIMO.OfficeLength.Points(view.PageMargin.ToPoints()); table.Top= OfficeIMO.OfficeLength.Points(view.PageMargin.ToPoints() + 72); table.Width= OfficeIMO.OfficeLength.Points(width); table.Height= OfficeIMO.OfficeLength.Points(height);
            table.ColumnWidths((widths).Select(tableLength => global::OfficeIMO.OfficeLength.Points(tableLength)).ToArray()); table.FirstRow = true;
            var rows = table.Rows;
            for (int r = 0; r <= count; r++) {
                rows[r].Height= global::OfficeIMO.OfficeLength.Points(r == 0 ? headerHeight : heights[start + r - 1]);
                for (int c = 0; c < part.Headers.Length; c++) {
                    var cell = rows[r].Cells[c]; cell.Text = r == 0 ? part.Headers[c] : part.Rows[start + r - 1][c];
                    cell.FontSize = global::OfficeIMO.OfficeLength.Points(12); cell.FontFamily = "Arial"; cell.Bold = r == 0; cell.TextAutoFit = PowerPointTextAutoFit.None;
                    cell.FillColor = OfficeColor.Parse(r == 0 ? "183047" : r % 2 == 1 ? "F4F7FA" : "FFFFFF");
                    cell.Color = OfficeIMO.OfficeColor.Parse(r == 0 ? "FFFFFF" : "183047"); cell.BorderColor = OfficeColor.Parse("E3EAF0");
                }
            }
            slide.Notes.Text = "Editable report data. Source revision " + view.ModelRevision + ". " + view.Kind;
        }
    }
}
