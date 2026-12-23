using System.Globalization;
using OfficeIMO.Excel.IWork;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.IWork;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.IWork;

public static partial class IWorkWorkflow {
    private static OfficeWorkflowConversionEvidence SaveNumbersPdf(IWorkDocument source,
        IWorkConversionOptions conversion, ExcelPdfExportOptions options, Stream output, CancellationToken token) {
        using NumbersExcelConversion editable = source.ToExcelPdfSource(conversion);
        editable.Report.RequireCompleteEditableReconstruction();
        RequireQualifiedNumbersPdfCharts(source, editable, token);
        var paddedTables = new Dictionary<string, IWorkTable>(StringComparer.OrdinalIgnoreCase);
        var gridsBySheet = new Dictionary<int, List<WorksheetCanvasGrid>>();
        foreach (NumbersWorksheetMapping mapping in editable.Report.WorksheetMappings) {
            token.ThrowIfCancellationRequested();
            if (mapping.SourceTableIndex is not int tableIndex) continue;
            IWorkNumbersSheet sheet = editable.Projection.Sheets[mapping.SourceSheetIndex - 1];
            IWorkTable table = sheet.Tables[tableIndex - 1];
            if (table.CellPaddings.Any()) paddedTables.Add(mapping.DestinationName, table);
            if (sheet.Tables.Count < 2 || sheet.TextBoxes.Count != 0
                || table.Geometry is not { Rotation: 0 } geometry
                || table.HiddenRows.Count != 0 || table.HiddenColumns.Count != 0) continue;
            if (!gridsBySheet.TryGetValue(mapping.SourceSheetIndex, out List<WorksheetCanvasGrid>? grids)) {
                grids = new List<WorksheetCanvasGrid>(sheet.Tables.Count);
                gridsBySheet.Add(mapping.SourceSheetIndex, grids);
            }
            grids.Add(new WorksheetCanvasGrid(mapping.DestinationName, geometry.LeftPoints, geometry.TopPoints,
                table.RowCount, table.ColumnCount, table.GetRowHeightPoints, table.GetColumnWidthPoints));
        }
        if (paddedTables.Count > 0) {
            if (options.WorksheetLayout != ExcelPdfWorksheetLayoutMode.WorksheetCanvas
                || !options.WorksheetFeatures.HasFlag(ExcelPdfWorksheetFeatures.ColumnWidths) || !options.WorksheetFeatures.HasFlag(ExcelPdfWorksheetFeatures.RowHeights)) {
                throw new NotSupportedException("Numbers PDF needs the worksheet canvas with row heights and column widths to render source cell padding.");
            }
        }
        // The worksheet cells stay typed, so the PDF formats them with the culture of the conversion unless it has its own.
        if (conversion.Culture != null && options.Culture == null) (options = options.Clone()).Culture = conversion.Culture;
        var groups = new List<WorksheetCanvasGroup>();
        for (int sheetIndex = 0; sheetIndex < editable.Projection.Sheets.Count; sheetIndex++) {
            token.ThrowIfCancellationRequested();
            IWorkNumbersSheet sheet = editable.Projection.Sheets[sheetIndex];
            if (sheet.Tables.Count < 2) continue;
            groups.Add(new WorksheetCanvasGroup(sheet.Name,
                gridsBySheet.TryGetValue(sheetIndex + 1, out List<WorksheetCanvasGrid>? grids) && grids.Count == sheet.Tables.Count
                    ? grids : Array.Empty<WorksheetCanvasGrid>()));
        }
        if (paddedTables.Count != 0 || groups.Count != 0) {
            options = options.Clone();
            if (paddedTables.Count != 0) options.WorksheetCellInsets = GetPadding;
            if (groups.Count != 0) options.WorksheetCanvasGroups = groups;
        }
        try {
            return SavePdf(() => editable.Value.ConvertToPdfWithEvidence(options, token), editable.Report, source, output, token);
        } catch (OfficeConversionException exception) when (groups.Count != 0 && output.CanSeek
            && exception.InnerException is IncompletePdfContentException
            && exception.Report.Diagnostics.Any(item => item.Code == "worksheet-positioned-canvas")) {
            // These bytes are held by the registered workflow's bounded staging stream.
            token.ThrowIfCancellationRequested();
            output.SetLength(0);
            output.Position = 0;
            options.WorksheetCanvasGroups = null;
            return SavePdf(() => editable.Value.ConvertToPdfWithEvidence(options, token).WithAdditionalWarnings(new[] {
                new PdfConversionWarning("OfficeIMO.Workflows.IWork", "IWORK_NUMBERS_PDF_POSITIONED_CONTENT_FALLBACK", "Numbers",
                    "The positioned grids could not retain all cell content. Worksheet pagination was used for the complete-content retry.",
                    severity: OfficeDiagnosticSeverity.Warning, lossKind: OfficeConversionLossKind.Approximation)
            }), editable.Report, source, output, token);
        }

        (double Left, double Top, double Right, double Bottom)? GetPadding(string sheet, int row, int column) =>
            paddedTables.TryGetValue(sheet, out IWorkTable? table) && row <= table.RowCount && column <= table.ColumnCount
                && table.GetPadding(row, column) is { } padding
                ? (padding.LeftPoints, padding.TopPoints, padding.RightPoints, padding.BottomPoints)
                : null;
    }

    private static void RequireQualifiedNumbersPdfCharts(IWorkDocument source, NumbersExcelConversion editable,
        CancellationToken token) {
        var report = new PdfConversionReport();
        const string message = "Numbers chart appearance and placement are not qualified for complete PDF conversion.";
        foreach (IWorkNumbersSheet sheet in editable.Projection.Sheets) {
            token.ThrowIfCancellationRequested();
            foreach (IWorkNumbersChart chart in sheet.Charts) {
                report.Add(new PdfConversionWarning("OfficeIMO.Workflows.IWork", "IWORK_NUMBERS_PDF_CHART_UNQUALIFIED",
                    sheet.Name, message, OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission,
                    details: new Dictionary<string, string> {
                        ["sourceRecordIdentifier"] = chart.SourceIdentity.RecordIdentifier.ToString(CultureInfo.InvariantCulture),
                        ["sourceEntryPath"] = chart.SourceIdentity.EntryPath
                    }));
            }
        }
        if (report.Warnings.Count == 0) return;

        var facts = Evidence(editable.Report, source).Facts.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
        facts["conversionStages"] = "iwork-editable,pdf";
        facts["conversionFailureStage"] = "pdf";
        facts["pdfReportAvailable"] = bool.TrueString;
        throw new OfficeConversionException(message, new OfficeWorkflowConversionEvidence(
            new OfficeConversionReport[] { editable.Report, report }, facts));
    }
}
