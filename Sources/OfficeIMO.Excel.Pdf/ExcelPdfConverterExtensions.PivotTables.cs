namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// A pivot table written without its output cells prints nothing. Render such pivots
        /// from their cache in an in-memory copy, so the caller's workbook is never changed,
        /// and report every pivot that cannot be rendered instead of dropping it silently.
        /// </summary>
        private static ExcelDocument? CreatePivotRenderedCopy(ExcelDocument document, ExcelPdfExportOptions options) {
            if (options.WorksheetRead == ExcelPdfWorksheetRead.Bounded) return null;
            var pending = new List<(string Sheet, string Pivot)>();
            foreach ((ExcelSheet sheet, string pivot) in ExcelSheet.GetPivotTablesWithoutRenderedCells(document, document.Sheets)) pending.Add((sheet.Name, pivot));

            if (pending.Count == 0) return null;
            // A write that fails halfway spoils the copy, which is rare: start over then, undoing each failed pivot.
            if (!TryRenderPivots(document, options, pending, undoFailedWrites: false, out ExcelDocument? copy)) {
                TryRenderPivots(document, options, pending, undoFailedWrites: true, out copy);
            }
            return copy;
        }

        /// <summary>
        /// Calculates the pivots in a new copy, which is null when none of them could be. Returns false, and reports
        /// nothing, when a failed write left the copy unusable.
        /// </summary>
        private static bool TryRenderPivots(ExcelDocument document, ExcelPdfExportOptions options, List<(string Sheet, string Pivot)> pending,
            bool undoFailedWrites, out ExcelDocument? rendered) {
            rendered = null;
            options.CancellationToken.ThrowIfCancellationRequested();
            ExcelDocument copy;
            try {
                var stream = new MemoryStream();
                document.Save(stream);
                stream.Position = 0;
                copy = ExcelDocument.Load(stream);
            } catch (Exception ex) when (ex is IOException or InvalidOperationException or NotSupportedException) {
                foreach ((string sheet, string pivot) in pending) ReportPivotNotRendered(options, sheet, pivot, ex.Message);
                return true;
            }

            var failures = new List<(string Sheet, string Pivot, string Reason)>();
            try {
                copy.SourceLayout = document.SourceLayout;
                foreach ((string sheetName, string pivot) in pending) {
                    options.CancellationToken.ThrowIfCancellationRequested();
                    ExcelSheet? sheet = GetWorkbookSheet(copy, sheetName);
                    try {
                        if (sheet == null) throw new InvalidOperationException("The worksheet was not found in the rendering copy.");
                        if (undoFailedWrites) sheet.MaterializePivotTable(pivot, cancellationToken: options.CancellationToken);
                        else if (!sheet.TryRenderPivotTable(pivot, options.CancellationToken)) return false;
                    } catch (Exception ex) when (ex is OfficeLimitExceededException or NotSupportedException or InvalidOperationException or ArgumentException) {
                        failures.Add((sheetName, pivot, ex.Message));
                    }
                }
                if (failures.Count < pending.Count) rendered = copy;
            } finally {
                if (rendered == null) copy.Dispose();
            }

            foreach ((string sheet, string pivot, string reason) in failures) ReportPivotNotRendered(options, sheet, pivot, reason);
            return true;
        }

        private static void ReportPivotNotRendered(ExcelPdfExportOptions options, string sheetName, string pivotName, string reason) =>
            AddWarning(
                options,
                sheetName,
                "pivot-table",
                $"Pivot table '{pivotName}' stores no rendered cells and could not be calculated from its cache, so it was not exported: {reason}",
                OfficeConversionLossKind.Omission);
    }
}
