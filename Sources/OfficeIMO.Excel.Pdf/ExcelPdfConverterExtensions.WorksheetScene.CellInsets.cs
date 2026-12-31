using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static (double Left, double Top, double Right, double Bottom)? GetWorksheetCellInsets(
            ExcelPdfExportOptions options, string sheetName, string? address) =>
            options.WorksheetCellInsets is { } lookup && ExcelA1.TryParseCellReferenceFast(address, out int row, out int column)
                ? lookup(sheetName, row, column)
                : null;

        private static (double Left, double Top, double Right, double Bottom)? GetWorksheetCellInsets(
            ExcelPdfExportOptions options, string sheetName, SheetCellReferences? references, int row, int column) =>
            options.WorksheetCellInsets == null ? null : GetWorksheetCellInsets(options, sheetName, references?[row, column]);

        private static void ApplyWorksheetCellInsets(PdfCore.PdfTableStyle style, string sheetName,
            SheetExportData data, ExcelPdfExportOptions options, double scale) {
            if (options.WorksheetCellInsets == null || data.CellReferences is not { } references) return;
            for (int row = 0; row < references.RowCount; row++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                for (int column = 0; column < references.ColumnCount; column++) {
                    var merge = data.MergedCells?.GetRegion(row, column);
                    if (merge != null && (merge.Row != row || merge.Column != column)) continue;
                    string? address = merge?.Span.ImageAnchorReference ?? references[row, column];
                    if (GetWorksheetCellInsets(options, sheetName, address) is not { } padding) continue;
                    style.SetCellPadding(row, column, new PdfCore.PdfCellPadding {
                        Left = OfficeLength.Points(padding.Left * scale),
                        Top = OfficeLength.Points(padding.Top * scale),
                        Right = OfficeLength.Points(padding.Right * scale),
                        Bottom = OfficeLength.Points(padding.Bottom * scale)
                    });
                }
            }
        }
    }
}
