using OfficeIMO.Excel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

internal sealed class ReportExcelPageGrid {
    private const double PixelsPerPoint = 96d / 72d;
    private const int HundredthsPerPoint = 100;
    private readonly int[] _columns;
    private readonly int[] _rows;

    private ReportExcelPageGrid(int[] columns, int[] rows) {
        _columns = columns;
        _rows = rows;
    }

    internal static ReportExcelPageGrid Create(ExcelSheet sheet, ReportPage page, string location, CancellationToken token) {
        int maxColumnWidth = (int)ExcelColumnWidth.Characters(255).ToLength(sheet).ToPixels();
        const int maxRowHeight = 409 * HundredthsPerPoint;
        int width = PageExtent(page.Width, PixelsPerPoint, maxColumnWidth, ExcelA1.MaxColumns, location);
        int height = PageExtent(page.Height, HundredthsPerPoint, maxRowHeight, ExcelA1.MaxRows, location);
        var columns = new SortedSet<int> { 0, width };
        var rows = new SortedSet<int> { 0, height };
        foreach (PlacedReportItem item in page.Items) {
            token.ThrowIfCancellationRequested();
            ReportRectangle bounds = item.Rectangle;
            ValidateItemBounds(item, page, location);
            if (item is not (PlacedReportText or PlacedReportFilledBox)) continue;

            var edges = GetEdges(bounds);
            if (edges.Left == edges.Right || edges.Top == edges.Bottom || edges.Right > width || edges.Bottom > height) {
                throw ReportExcelExtensions.LayoutError(location, item is PlacedReportText
                    ? "A textbox is smaller than the worksheet coordinate grid."
                    : "A positioned fill is smaller than the worksheet coordinate grid.");
            }
            columns.Add(edges.Left);
            columns.Add(edges.Right);
            rows.Add(edges.Top);
            rows.Add(edges.Bottom);
        }
        var grid = new ReportExcelPageGrid(
            FitDimensions(columns, maxColumnWidth, ExcelA1.MaxColumns, location, token),
            FitDimensions(rows, maxRowHeight, ExcelA1.MaxRows, location, token));
        if (HasOverlap(page.Items.OfType<PlacedReportText>().Select(item => grid.GetCells(item.Rectangle)), token)) {
            throw ReportExcelExtensions.LayoutError(location, "Overlapping textboxes cannot be represented as distinct editable cells.");
        }
        return grid;
    }

    internal static void ValidateItemBounds(PlacedReportItem item, ReportPage page, string location) {
        ReportRectangle bounds = item.Rectangle;
        bool hasExtent = item is PlacedReportRule
            ? (bounds.Width > 0 && bounds.Height == 0) || (bounds.Width == 0 && bounds.Height > 0)
            : bounds.Width > 0 && bounds.Height > 0;
        if (!(bounds.Left >= 0 && bounds.Top >= 0 && hasExtent
            && bounds.Left + bounds.Width <= page.Width + .001 && bounds.Top + bounds.Height <= page.Height + .001)) {
            throw ReportExcelExtensions.LayoutError(location, "An item lies outside the worksheet page bounds.");
        }
    }

    internal CellRectangle GetCells(ReportRectangle bounds) {
        var edges = GetEdges(bounds);
        return new CellRectangle(Array.BinarySearch(_columns, edges.Left) + 1, Array.BinarySearch(_rows, edges.Top) + 1,
            Array.BinarySearch(_columns, edges.Right), Array.BinarySearch(_rows, edges.Bottom));
    }

    internal void ApplyDimensions(ExcelSheet sheet, CancellationToken token) {
        var columnWidths = new Dictionary<int, ExcelColumnWidth>(_columns.Length - 1);
        for (int i = 1; i < _columns.Length; i++) {
            token.ThrowIfCancellationRequested();
            columnWidths.Add(i, ExcelColumnWidth.Length(OfficeLength.Pixels(_columns[i] - _columns[i - 1])));
        }
        sheet.ColumnWidths(columnWidths);
        for (int i = 1; i < _rows.Length; i++) {
            token.ThrowIfCancellationRequested();
            sheet.SetExactRowHeight(i, OfficeLength.Points(RowPoint(_rows[i] - _rows[i - 1])));
        }
    }

    internal string PrintArea(ExcelSheet sheet) => "A1:" + sheet.Cell(_rows.Length - 1, _columns.Length - 1).Address;

    internal static ReportRectangle Snap(ReportRectangle rectangle) {
        var edges = GetEdges(rectangle);
        return new ReportRectangle(ColumnPoint(edges.Left), RowPoint(edges.Top),
            ColumnPoint(edges.Right - edges.Left), RowPoint(edges.Bottom - edges.Top));
    }

    internal static bool HasOverlap(IEnumerable<CellRectangle> rectangles, CancellationToken token) {
        var starts = rectangles.OrderBy(cells => cells.Top).ToArray();
        var ends = starts.OrderBy(cells => cells.Bottom).ToArray();
        var active = new SortedSet<CellRectangle>(Comparer<CellRectangle>.Create((left, right) => left.Left.CompareTo(right.Left)));
        int end = 0;
        foreach (var cells in starts) {
            token.ThrowIfCancellationRequested();
            while (end < ends.Length && ends[end].Bottom < cells.Top) active.Remove(ends[end++]);
            // Active regions are disjoint in this row. Only the nearest regions on either side can overlap.
            var previous = active.GetViewBetween(default, cells).Max;
            var next = active.GetViewBetween(cells, new CellRectangle(int.MaxValue, 0, 0, 0)).Min;
            if (previous.Right >= cells.Left || (next.Left != 0 && next.Left <= cells.Right)) {
                return true;
            }
            active.Add(cells);
        }
        return false;
    }

    private static int PageExtent(double points, double scale, int maxSpan, int limit, string location) {
        if (!(points * scale >= .5 && points * scale <= Math.Min((long)maxSpan * limit, int.MaxValue))) {
            throw ReportExcelExtensions.LayoutError(location, "The page dimensions exceed the worksheet grid.");
        }
        return ToGrid(points, scale);
    }

    private static int[] FitDimensions(SortedSet<int> coordinates, int maxSpan, int limit, string location, CancellationToken token) {
        var boundaries = new List<int> { 0 };
        foreach (int coordinate in coordinates) {
            int previous = boundaries[boundaries.Count - 1];
            while (previous < coordinate) {
                token.ThrowIfCancellationRequested();
                if (boundaries.Count > limit) {
                    throw ReportExcelExtensions.LayoutError(location, "The number of page intervals exceeds the worksheet grid.");
                }
                previous += Math.Min(maxSpan, coordinate - previous);
                boundaries.Add(previous);
            }
        }
        return boundaries.ToArray();
    }

    internal static CellRectangle GetEdges(ReportRectangle bounds) => new(ToGrid(bounds.Left, PixelsPerPoint),
        ToGrid(bounds.Top, HundredthsPerPoint), ToGrid(bounds.Left + bounds.Width, PixelsPerPoint),
        ToGrid(bounds.Top + bounds.Height, HundredthsPerPoint));

    private static int ToGrid(double points, double scale) => (int)Math.Round(points * scale, MidpointRounding.AwayFromZero);

    internal static double ColumnPoint(int coordinate) => coordinate / PixelsPerPoint;
    internal static int ColumnPixelsRequired(double width) => (int)Math.Ceiling(width * PixelsPerPoint);
    internal static double RowPoint(int coordinate) => coordinate / (double)HundredthsPerPoint;

    internal readonly record struct CellRectangle(int Left, int Top, int Right, int Bottom);
}
