using OfficeIMO.Excel.IWork;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.IWork;

namespace OfficeIMO.Workflows.IWork;

public static partial class IWorkWorkflow {
    private static OfficeWorkflowConversionEvidence SaveNumbersPdf(IWorkSourceDocument source,
        IWorkConversionOptions conversion, ExcelPdfExportOptions options, Stream output, CancellationToken token) {
        using NumbersToExcelResult editable = source.ToExcelPdfSource(conversion);
        editable.Report.RequireCompleteEditableReconstruction();
        var paddedTables = new Dictionary<string, IWorkTable>(StringComparer.OrdinalIgnoreCase);
        foreach (NumbersWorksheetMapping mapping in editable.WorksheetMappings) {
            token.ThrowIfCancellationRequested();
            if (mapping.SourceTableIndex is not int tableIndex) continue;
            IWorkTable table = editable.Projection.Sheets[mapping.SourceSheetIndex - 1].Tables[tableIndex - 1];
            if (table.CellPaddings.Any()) paddedTables.Add(mapping.DestinationName, table);
        }
        if (paddedTables.Count > 0) {
            if (options.WorksheetLayout != ExcelPdfWorksheetLayoutMode.WorksheetCanvas
                || !options.UseWorksheetColumnWidths || !options.UseWorksheetRowHeights) {
                throw new NotSupportedException("Numbers PDF needs the worksheet canvas with row heights and column widths to render source cell padding.");
            }
            options = options.Clone();
            options.WorksheetCellInsets = GetPadding;
        }
        return SavePdf(() => editable.Value.ConvertToPdfWithEvidence(options, token), editable.Report, source, output, token);

        (double Left, double Top, double Right, double Bottom)? GetPadding(string sheet, int row, int column) =>
            paddedTables.TryGetValue(sheet, out IWorkTable? table) && row <= table.RowCount && column <= table.ColumnCount
                && table.GetPadding(row, column) is { } padding
                ? (padding.LeftPoints, padding.TopPoints, padding.RightPoints, padding.BottomPoints)
                : null;
    }
}
