namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// Reports worksheet content the PDF never draws: comments and notes, sparklines, native
        /// in-cell pictures, embedded OLE objects without a stored picture and form controls. When the export covers only some cells (a print
        /// area, a row limit or hidden rows and columns), comments, sparklines and in-cell pictures count only in those cells.
        /// </summary>
        private static void ReportWorksheetContentOmissions(ExcelSheet? workbookSheet, ExcelPdfExportOptions options, string sheetName,
            ExportedCellSet? exportedCells) {
            if (workbookSheet == null) return;
            bool Exported(string reference) {
                if (exportedCells == null) return true;
                int sheetSeparator = reference.LastIndexOf('!');
                string cell = sheetSeparator >= 0 ? reference.Substring(sheetSeparator + 1) : reference;
                int rangeSeparator = cell.IndexOf(':');
                (int row, int column) = ExcelA1.ParseCellRef(NormalizeCellReference(rangeSeparator >= 0 ? cell.Substring(0, rangeSeparator) : cell));
                return exportedCells.Contains(row, column);
            }

            // A threaded comment keeps a legacy note on the same cell for older readers, so count cells, not parts.
            var commentedCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelCommentInfo comment in workbookSheet.GetComments())
                if (Exported(comment.CellReference)) commentedCells.Add(comment.CellReference);
            foreach (ExcelThreadedCommentInfo thread in workbookSheet.GetThreadedComments())
                if (Exported(thread.CellReference)) commentedCells.Add(thread.CellReference);
            ReportOmitted(options, sheetName, OfficeDiagnosticCodes.CommentsOmitted, commentedCells.Count,
                " cell(s) with comments or notes are not shown in the PDF. The cell values are kept without the comment text.");

            ReportOmitted(options, sheetName, OfficeDiagnosticCodes.SparklinesOmitted, workbookSheet.GetSparklines().Count(sparkline => Exported(sparkline.LocationRange)),
                " sparkline(s) are not drawn in the PDF.");
            ReportOmitted(options, sheetName, "worksheet-image", workbookSheet.GetInCellImageCellReferences().Count(Exported),
                " in-cell picture(s) are not drawn in the PDF.");
            ReportOmitted(options, sheetName, OfficeDiagnosticCodes.EmbeddedObjectsOmitted,
                workbookSheet.CountOleObjects() - (options.Uses(ExcelPdfWorksheetFeatures.Images) ? workbookSheet.GetObjectPreviews().Count : 0),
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
