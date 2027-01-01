using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// Horizontal cell padding of the worksheet canvas, in unscaled points: three
        /// pixels, so text and numbers keep clear of the gridlines as they do in Excel.
        /// </summary>
        private const double WorksheetCellPaddingX = ExcelRowHeightFitter.CellPadding;

        /// <summary>
        /// Prepares worksheet text layout after fonts are registered: a shared measurer
        /// and Excel's automatic heights for rows that store no explicit height.
        /// </summary>
        private static void ApplyWorksheetTextLayout(
            ExcelDocument document,
            PdfCore.PdfCreateOptions pdfOptions,
            ExcelPdfExportOptions options,
            IReadOnlyList<WorksheetPdfExportPlan> plans) {
            if (options.WorksheetLayout != ExcelPdfWorksheetLayoutMode.WorksheetCanvas) return;
            OfficeFontInfo? defaultFont = document.GetWorkbookDefaultFontInfo();
            // Sheets share the parsed fonts, which are large and stay in memory until the last sheet is drawn.
            var createMeasure = PdfCore.PdfWriter.CreateDrawingTextMeasureFactory(pdfOptions);
            foreach (WorksheetPdfExportPlan plan in plans) {
                var measurer = new ExcelCellTextMeasurer(
                    createMeasure(),
                    defaultFont?.FamilyName,
                    GetDefaultTableFontSize(options),
                    plan.Sheet?.GetWorkbookFontRowHeight() ?? plan.Geometry.DefaultRowHeight,
                    defaultFont,
                    PdfCore.PdfWriter.EffectiveRichFontSize);
                plan.TextMeasurer = measurer;
                if (FitsRowsToText(options)) {
                    plan.Geometry.AutomaticRowHeight = plan.Sheet != null
                        ? CreateRowHeightFitter(plan.Sheet, plan.Geometry.DefaultRowHeight, column => GetWorksheetColumnWidthPoints(plan.Geometry, column, printed: false), measurer, options, plan.FormulaValues).GetHeight
                        : CalculateAutomaticRowHeights(plan, measurer, options, document.DateSystem);
                }
            }
        }

        private static bool FitsRowsToText(ExcelPdfExportOptions options) => options.WorksheetLayout == ExcelPdfWorksheetLayoutMode.WorksheetCanvas
            && options.Uses(ExcelPdfWorksheetFeatures.RowHeights) && options.Uses(ExcelPdfWorksheetFeatures.CellStyles);

        /// <summary>
        /// The cell sizes that pictures, charts, shapes and groups are read with. The fonts of the PDF are chosen from what
        /// the sheets show, drawings included, so rows are fitted here to the fonts installed.
        /// </summary>
        private static ExcelWorksheetGeometryIndex CreateDrawingGeometry(ExcelSheet sheet, ExcelPdfExportOptions options,
            IReadOnlyDictionary<(int Row, int Column), object?>? formulaValues) {
            ExcelWorksheetGeometryIndex geometry = ExcelPartRef.Worksheet(sheet).CreateWorksheetGeometry();
            if (!FitsRowsToText(options)) return geometry;
            OfficeFontInfo? font = sheet.Document.GetWorkbookDefaultFontInfo();
            var canvas = OfficeDrawingTextLayout.CreateMetrics(null);
            var measurer = new ExcelCellTextMeasurer(canvas.MeasureText, font?.FamilyName, GetDefaultTableFontSize(options), sheet.GetWorkbookFontRowHeight(),
                font, PdfCore.PdfWriter.EffectiveRichFontSize);
            geometry.AutomaticRowHeight = CreateRowHeightFitter(sheet, geometry.DefaultRowHeightPoints, column => geometry.GetColumnLength(column).ToPoints(), measurer, options, formulaValues).GetHeight;
            return geometry;
        }

        private static ExcelRowHeightFitter CreateRowHeightFitter(ExcelSheet sheet, double defaultRowHeight, Func<int, double> columnWidth, ExcelCellTextMeasurer measurer,
            ExcelPdfExportOptions options, IReadOnlyDictionary<(int Row, int Column), object?>? formulaValues) => new(sheet, measurer, defaultRowHeight, columnWidth, options.Culture) {
                Insets = options.WorksheetCellInsets is { } lookup ? (row, column) => lookup(sheet.Name, row, column) : null,
                IndentWidth = style => ExcelIndentPoints * (style.Indent ?? 0U) * (IsDistributed(style.HorizontalAlignmentToken) ? 2D : 1D),
                CalculatedText = formulaValues is { Count: > 0 } ? (row, column, style) => formulaValues.TryGetValue((row, column), out object? value)
                    ? FormatCellValue(value, style, string.Empty, sheet.Document.DateSystem, options.Culture) : null : null,
                // A PDF keeps text that is longer than the tallest row of Excel.
                MaximumHeight = double.MaxValue
            };

        /// <summary>The automatic heights of a sheet that was read within limits, from the cells that were read.</summary>
        private static Func<int, double>? CalculateAutomaticRowHeights(WorksheetPdfExportPlan plan, ExcelCellTextMeasurer measurer, ExcelPdfExportOptions options,
            ExcelDateSystem dateSystem) {
            SheetExportData data = plan.ExportData;
            SheetCellReferences? references = data.CellReferences;
            ExcelCellStyleInfo?[,]? styles = data.Styles;
            if (references == null || styles == null) return null;
            int rows = Math.Min(plan.ExportedRows, data.Values.GetLength(0));
            int columns = data.Values.GetLength(1);
            Dictionary<int, double>? heights = null;
            var columnWidths = new double[columns];
            for (int column = 0; column < columns; column++) columnWidths[column] = GetExportedColumnWidthPoints(plan, column);
            for (int row = 0; row < rows; row++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                int sourceRow = references.SourceRow(row);
                if (HasStoredRowHeight(plan.Geometry, sourceRow)) continue;
                double height = 0D;
                for (int column = 0; column < columns; column++) {
                    ExcelCellStyleInfo? style = styles[row, column];
                    if (style == null) continue;
                    // Like Excel, a merge across rows never sizes a row, and merged text is
                    // not wrapped for sizing; its font still sets the line height.
                    MergeRegion? region = data.MergedCells?.GetRegion(row, column);
                    if (region != null && region.Span.RowSpan > 1) continue;
                    if (region != null && (region.Row != row || region.Column != column)) continue;

                    IReadOnlyList<ExcelCellTextPart>? parts = null;
                    if (style.WrapsLines || style.TextRotation is not (null or 0) || HasRichText(data, row, column)) {
                        string text = data.Values[row, column] is { } value
                            ? FormatCellValue(value, style, string.Empty, dateSystem, options.Culture) : string.Empty;
                        parts = GetAllCellTextParts(data, row, column, text, style);
                    }
                    height = Math.Max(height, measurer.GetCellHeight(style, parts, region == null ? columnWidths[column] : double.MaxValue,
                        GetWorksheetCellInsets(options, plan.SheetName, references, row, column)));
                }

                height = ExcelRowHeightFitter.RoundUp(height, plan.Geometry.DefaultRowHeight, double.MaxValue);
                if (height > 0D) (heights ??= new Dictionary<int, double>())[sourceRow] = height;
            }

            return heights == null ? null : row => heights.TryGetValue(row, out double height) ? height : 0D;
        }

        private static bool HasStoredRowHeight(WorksheetGeometryData geometry, int sourceRow) =>
            geometry.RowsByIndex.TryGetValue(sourceRow, out ExcelRowInfo? definition) && definition.StoredHeight is double height && height > 0D;
    }
}
