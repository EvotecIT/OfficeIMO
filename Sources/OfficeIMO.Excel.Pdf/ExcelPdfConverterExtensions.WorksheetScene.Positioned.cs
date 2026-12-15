using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf;

public static partial class ExcelPdfConverterExtensions {
    private static Dictionary<string, List<PositionedWorksheetGrid>>? PreparePositionedWorksheetGroups(
        IReadOnlyList<WorksheetPdfExportPlan> plans, ExcelPdfExportOptions options) {
        if (options.WorksheetCanvasGroups is not { Count: > 0 } groups) return null;
        var plansByName = plans.ToLookup(plan => plan.SheetName, StringComparer.OrdinalIgnoreCase);
        var placed = new Dictionary<string, List<PositionedWorksheetGrid>>(StringComparer.OrdinalIgnoreCase);
        foreach (WorksheetCanvasGroup group in groups) {
            options.CancellationToken.ThrowIfCancellationRequested();
            List<PositionedWorksheetGrid>? grids = PreparePositionedWorksheetGroup(group, plansByName, options);
            if (grids == null) {
                AddWarning(options, group.Name, "worksheet-positioned-canvas-fallback",
                    "The source grids could not share one PDF page with their supplied layout and the selected options. Each grid uses worksheet pagination.");
                continue;
            }

            foreach (PositionedWorksheetGrid grid in grids) placed.Add(grid.Plan.SheetName, grids);
            options.Report.Add(new PdfCore.PdfConversionWarning("OfficeIMO.Excel.Pdf", "worksheet-positioned-canvas", group.Name,
                "The source grids share one PDF page with their supplied dimensions and relative positions.",
                severity: OfficeDiagnosticSeverity.Information, lossKind: OfficeConversionLossKind.None));
        }
        return placed;
    }

    private static List<PositionedWorksheetGrid>? PreparePositionedWorksheetGroup(WorksheetCanvasGroup group,
        ILookup<string, WorksheetPdfExportPlan> plansByName, ExcelPdfExportOptions options) {
        if (group.Grids.Count < 2 || options.WorksheetLayout != ExcelPdfWorksheetLayoutMode.WorksheetCanvas
            || options.IncludeSheetHeadings || !options.Uses(ExcelPdfWorksheetFeatures.ColumnWidths) || !options.Uses(ExcelPdfWorksheetFeatures.RowHeights)) return null;

        global::OfficeIMO.OfficePageSize size = GetEffectivePageSize(options, null);
        global::OfficeIMO.OfficeInsets margins = GetEffectiveMargins(options, null);
        double pageWidth = size.Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints();
        double pageHeight = size.Height.ToPoints() - margins.Top.ToPoints() - margins.Bottom.ToPoints();
        double originLeft = group.Grids.Min(grid => grid.Left);
        double originTop = group.Grids.Min(grid => grid.Top);
        var grids = new List<PositionedWorksheetGrid>(group.Grids.Count);
        foreach (WorksheetCanvasGrid grid in group.Grids) {
            options.CancellationToken.ThrowIfCancellationRequested();
            WorksheetPdfExportPlan[] matches = plansByName[grid.Worksheet].Take(2).ToArray();
            if (matches.Length != 1) return null;
            WorksheetPdfExportPlan plan = matches[0];
            if (!CanPositionWorksheetGrid(plan, grid)) return null;

            double left = grid.Left - originLeft;
            double top = grid.Top - originTop;
            double[]? widths = ReadPositionedGridSizes(grid.ColumnCount, grid.ColumnWidth, pageWidth - left, out double width);
            double[]? heights = ReadPositionedGridSizes(grid.RowCount, grid.RowHeight, pageHeight - top, out double height);
            if (widths == null || heights == null) return null;

            var positioned = new PositionedWorksheetGrid(plan, left, top, width, height, widths, heights);
            if (grids.Any(other => left < other.Left + other.Width && other.Left < left + width
                && top < other.Top + other.Height && other.Top < top + height)) return null;
            grids.Add(positioned);
        }
        return grids;
    }

    private static bool CanPositionWorksheetGrid(WorksheetPdfExportPlan plan, WorksheetCanvasGrid grid) =>
        plan.HasTable && plan.ExportedRows == grid.RowCount && plan.ExportData.Values.GetLength(1) == grid.ColumnCount
        && plan.Geometry.FirstRow == 1 && plan.Geometry.FirstColumn == 1
        && !HasPositionedPrintOverrides(plan)
        && plan.ManualRowBreaks.Count == 0 && plan.ManualColumnBreaks.Count == 0
        && plan.ExportData.PrintTitleColumnIndexes.Count == 0
        && plan.Images.Count == 0 && plan.Charts.Count == 0 && plan.DrawingObjects.Count == 0
        && !plan.RightToLeft && !plan.ClipToExportRange;

    private static bool HasPositionedPrintOverrides(WorksheetPdfExportPlan plan) =>
        plan.PageSetup is { Orientation: not null } or { PaperSizeCode: not null } or { Scale: not null }
            or { FitToWidth: not null } or { FitToHeight: not null } or { Margins: not null }
        || plan.PrintOptions is { HorizontalCentered: true } or { VerticalCentered: true }
        || plan.HeaderFooter is { } running && (running.DifferentFirstPage || running.DifferentOddAndEvenPages
            || running.HeaderHasPicturePlaceholder || running.FooterHasPicturePlaceholder || running.SourceImageByteCount > 0
            || EnumerateHeaderFooterTextZones(running).Any(text => !string.IsNullOrEmpty(text)));

    private static double[]? ReadPositionedGridSizes(int count, Func<int, double?> sourceSize,
        double available, out double total) {
        total = 0D;
        if (count < 1 || !(available >= count) || double.IsInfinity(available)) return null;
        var sizes = new double[count];
        for (int index = 0; index < count; index++) {
            if (sourceSize(index + 1) is not double points || !(points >= 1D)) return null;
            total += points;
            if (total > available) return null;
            sizes[index] = points;
        }
        return sizes;
    }

    private static void AddPositionedWorksheetPage(PdfCore.PdfDocument pdf,
        ExcelDateSystem dateSystem, List<PositionedWorksheetGrid> grids, ExcelPdfExportOptions options,
        IReadOnlyDictionary<string, string> sheetDestinations, IReadOnlyDictionary<string, string> cellDestinations,
        PdfCore.PdfStandardFont defaultFontFamily) {
        global::OfficeIMO.OfficeInsets margins = GetEffectiveMargins(options, null);
        pdf.Section(page => {
            ApplyWorksheetPageSetup(page, null, options);
            foreach (PositionedWorksheetGrid grid in grids) {
                options.CancellationToken.ThrowIfCancellationRequested();
                WorksheetPdfExportPlan plan = grid.Plan;
                var chunk = new TableChunk(Enumerable.Range(0, grid.RowHeights.Length).ToArray(),
                    plan.ExportData.HeaderRowCount, 0, grid.ColumnWidths.Length);
                page.Content(content => content.Item(item => item.Bookmark(plan.BookmarkName)));
                page.Canvas(canvas => RenderWorksheetScene(canvas, plan, chunk, options, sheetDestinations,
                    cellDestinations, defaultFontFamily, margins, grid.Width, grid.Height, 1D, 0D, true, dateSystem,
                    positioned: grid));
            }
        });
    }

    private sealed class PositionedWorksheetGrid(WorksheetPdfExportPlan plan, double left, double top,
        double width, double height, double[] columnWidths, double[] rowHeights) {
        public WorksheetPdfExportPlan Plan { get; } = plan;
        public double Left { get; } = left;
        public double Top { get; } = top;
        public double Width { get; } = width;
        public double Height { get; } = height;
        public double[] ColumnWidths { get; } = columnWidths;
        public double[] RowHeights { get; } = rowHeights;
    }
}
