namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// Reports worksheet content the PDF never draws: comments and notes, sparklines, native
        /// in-cell pictures, embedded OLE objects and form controls.
        /// </summary>
        private static void ReportWorksheetContentOmissions(ExcelSheet? workbookSheet, ExcelPdfExportOptions options, string sheetName) {
            if (workbookSheet == null) return;

            // A threaded comment keeps a legacy note on the same cell for older readers, so count cells, not parts.
            var commentedCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelCommentInfo comment in workbookSheet.GetComments()) commentedCells.Add(comment.CellReference);
            foreach (ExcelThreadedCommentInfo thread in workbookSheet.GetThreadedComments()) commentedCells.Add(thread.CellReference);
            ReportOmitted(options, sheetName, OfficeDiagnosticCodes.CommentsOmitted, commentedCells.Count,
                " cell(s) with comments or notes are not shown in the PDF. The cell values are kept without the comment text.");

            ReportOmitted(options, sheetName, OfficeDiagnosticCodes.SparklinesOmitted, workbookSheet.GetSparklines().Count,
                " sparkline(s) are not drawn in the PDF.");
            ReportOmitted(options, sheetName, "worksheet-image", workbookSheet.GetInCellImageCellReferences().Count,
                " in-cell picture(s) are not drawn in the PDF.");
            ReportOmitted(options, sheetName, OfficeDiagnosticCodes.EmbeddedObjectsOmitted, workbookSheet.CountOleObjects(),
                " embedded OLE object(s) are not drawn in the PDF.");
            ReportOmitted(options, sheetName, OfficeDiagnosticCodes.FormControlsOmitted, workbookSheet.CountFormControls(),
                " form or ActiveX control(s) are not drawn in the PDF.");
        }

        private static void ReportOmitted(ExcelPdfExportOptions options, string sheetName, string code, int count, string message) {
            if (count == 0) return;
            AddWarning(options, sheetName, code, count.ToString(CultureInfo.InvariantCulture) + message, OfficeConversionLossKind.Omission);
        }
    }
}
