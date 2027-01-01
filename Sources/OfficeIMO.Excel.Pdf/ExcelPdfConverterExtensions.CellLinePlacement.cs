using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>The width of one level of indent on the screen, in points: twelve pixels, whatever the font.</summary>
        private const double ExcelIndentPoints = 9D;

        private static bool IsDistributed(string? alignment) => string.Equals(alignment, "distributed", StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// The width the indent of a cell takes from its text on the screen, in points. Distributed text is indented on both
        /// sides. Centered and justified text has no indent in Excel, also when its format still holds one.
        /// </summary>
        private static double GetScreenIndentWidth(ExcelCellStyleInfo? style) => style?.Indent is uint indent && indent > 0U
            ? indent * ExcelIndentPoints * (style.HorizontalAlignmentToken?.Trim().ToLowerInvariant() switch {
                null or "" or "general" or "left" or "right" => 1D,
                "distributed" => 2D,
                _ => 0D
            }) : 0D;

        /// <summary>The width the indent of a cell takes from its text, in unscaled points.</summary>
        private static double GetIndentWidth(WorksheetPdfExportPlan plan, ExcelCellStyleInfo? style) =>
            GetScreenIndentWidth(style) * (plan.Geometry.PrintScale?.Columns ?? 1D);

        /// <summary>Indents text from the side it is aligned to.</summary>
        private static void ApplyWorksheetIndents(PdfCore.PdfTableStyle style, WorksheetPdfExportPlan plan, SheetExportData data, ExcelPdfExportOptions options, double scale) {
            ExcelCellStyleInfo?[,] styles = data.Styles!;
            for (int row = 0; row < styles.GetLength(0); row++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                for (int column = 0; column < styles.GetLength(1); column++) {
                    if (data.Values[row, column] == null) continue;
                    ExcelCellStyleInfo? cell = styles[row, column];
                    double label = GetStructuredTableCellVisual(data.StructuredTables, data.CellReferences, row, column)?.LabelIndent ?? 0D;
                    if (label <= 0D && cell is not { Indent: > 0U }) continue;
                    string alignment = cell?.HorizontalAlignmentToken?.Trim().ToLowerInvariant() ?? string.Empty;
                    bool distributed = alignment == "distributed", right = alignment == "right";
                    if (!distributed && !right && alignment is not ("" or "general" or "left")) continue;
                    double indent = (label > 0D ? label * (plan.Geometry.PrintScale?.Columns ?? 1D) : GetIndentWidth(plan, cell)) * scale;
                    if (distributed) indent /= 2D;
                    PdfCore.PdfCellPadding padding = style.CellPaddings != null && style.CellPaddings.TryGetValue((row, column), out PdfCore.PdfCellPadding? known)
                        ? known.Clone() : new PdfCore.PdfCellPadding();
                    if (!right) padding.Left = OfficeLength.Points((padding.Left ?? style.CellPaddingLeft ?? OfficeLength.Zero).ToPoints() + indent);
                    if (right || distributed) padding.Right = OfficeLength.Points((padding.Right ?? style.CellPaddingRight ?? OfficeLength.Zero).ToPoints() + indent);
                    style.SetCellPadding(row, column, padding);
                }
            }
        }

        /// <summary>
        /// Where Excel puts the lines of each cell. Single lines at the bottom of a row share one baseline, which the font with the
        /// deepest descent sets. Lines that wrap end at the baseline of their own font, and justified lines fill the cell.
        /// </summary>
        private static Dictionary<(int Row, int Column), PdfCore.PdfCellLinePlacement>? CreateCellLinePlacements(
            WorksheetPdfExportPlan plan, SheetExportData data, ExcelPdfExportOptions options, double scale) {
            ExcelCellStyleInfo?[,] styles = data.Styles!;
            Dictionary<(int Row, int Column), PdfCore.PdfCellLinePlacement>? placements = null;
            double bodySize = GetDefaultTableFontSize(options);
            double body = ExcelDefaultCellSizes.GetRowDescent(options.WorkbookFontFamily, bodySize);
            int columns = styles.GetLength(1);
            for (int row = 0; row < styles.GetLength(0); row++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                double deepest = body;
                for (int column = 0; column < columns; column++)
                    if (data.Values[row, column] != null && data.MergedCells?.GetRegion(row, column) is not { Span.RowSpan: > 1 })
                        deepest = Math.Max(deepest, Descent(styles[row, column]));
                for (int column = 0; column < columns; column++) {
                    if (data.Values[row, column] == null) continue;
                    ExcelCellStyleInfo? style = styles[row, column];
                    // A cell with insets of its own places its text within them.
                    if (GetWorksheetCellInsets(options, plan.SheetName, data.CellReferences, row, column) != null) continue;
                    string vertical = style?.VerticalAlignmentToken?.Trim().ToLowerInvariant() ?? string.Empty;
                    bool spreads = ExcelCellStyleInfo.SpreadsText(vertical);
                    if (!spreads && vertical is not ("" or "bottom")) continue;
                    bool ownLine = style?.WrapsLines == true || data.MergedCells?.GetRegion(row, column) is { Span.RowSpan: > 1 };
                    (placements ??= new())[(row, column)] = new PdfCore.PdfCellLinePlacement(spreads,
                        spreads ? null : ExcelDefaultCellSizes.GetPrintedBaseline(ownLine ? Descent(style) : deepest, scale));
                }
            }
            return placements;

            double Descent(ExcelCellStyleInfo? style) => ExcelDefaultCellSizes.GetRowDescent(style?.FontFamily ?? options.WorkbookFontFamily, style?.FontSize?.ToPoints() ?? bodySize);
        }
    }
}
