using OfficeIMO.Excel.Utilities;
using System.Text;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>Reads the runs of the cells with mixed formatting, by cell reference, or null when there are none.</summary>
        private static Dictionary<string, IReadOnlyList<ExcelRichTextRun>>? ReadRichTextData(ExcelSheet? workbookSheet, object?[,] values,
            ExcelCellStyleInfo?[,]? styles, string?[,]? cellReferences, Lazy<bool> sharedStringsMayHaveRuns, ExcelPdfExportOptions options) {
            if (workbookSheet == null || cellReferences == null || !options.Uses(ExcelPdfWorksheetFeatures.CellStyles)) return null;
            Dictionary<string, IReadOnlyList<ExcelRichTextRun>>? result = null;
            var cache = new Dictionary<(int Index, int Font), IReadOnlyList<ExcelRichTextRun>>();
            var plainStyle = new ExcelCellStyleInfo();
            for (int row = 0; row < values.GetLength(0); row++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                for (int column = 0; column < values.GetLength(1); column++) {
                    if (values[row, column] is not string { Length: > 0 } || cellReferences[row, column] is not string reference) continue;
                    (int Row, int Col) cell = ExcelA1.ParseCellRef(reference);
                    IReadOnlyList<ExcelRichTextRun> runs = workbookSheet.GetDisplayRichText(cell.Row, cell.Col,
                        GetCellStyle(styles, row, column) ?? plainStyle, sharedStringsMayHaveRuns.Value, cache);
                    if (runs.Count == 0) continue;
                    result ??= new Dictionary<string, IReadOnlyList<ExcelRichTextRun>>(StringComparer.Ordinal);
                    result[reference] = runs;
                }
            }

            return result;
        }

        /// <summary>
        /// Splits the displayed text of a cell into its runs, or returns null when the cell has one format. The words a
        /// number format puts around the text are in the font of the cell.
        /// </summary>
        private static IReadOnlyList<ExcelCellTextPart>? GetCellTextParts(IReadOnlyDictionary<string, IReadOnlyList<ExcelRichTextRun>>? richText,
            string? cellReference, string text, ExcelCellStyleInfo? style) {
            if (richText == null || cellReference == null || !richText.TryGetValue(cellReference, out IReadOnlyList<ExcelRichTextRun>? runs)) return null;
            return ExcelCellTextPart.FromRuns(runs, text, style);
        }

        private static IReadOnlyList<ExcelCellTextPart> GetAllCellTextParts(SheetExportData data, int row, int column, string text, ExcelCellStyleInfo? style) =>
            GetCellTextParts(data.RichText, GetTextReference(data, row, column),
                text, style) ?? new[] { new ExcelCellTextPart(text, style) };

        private static bool HasRichText(SheetExportData data, int row, int column) =>
            data.RichText != null && GetTextReference(data, row, column) is { } reference && data.RichText.ContainsKey(reference);

        // The text of merged cells belongs to their first cell.
        private static string? GetTextReference(SheetExportData data, int row, int column) =>
            data.MergedCells?.GetSpan(row, column)?.ImageAnchorReference ?? data.CellReferences?[row, column];
    }
}
