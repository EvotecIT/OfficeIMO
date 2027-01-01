using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static ExcelSheet? GetWorkbookSheet(ExcelDocument document, string sheetName) {
            foreach (ExcelSheet sheet in document.Sheets) {
                if (string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase)) {
                    return sheet;
                }
            }

            return null;
        }

        private static bool HasHiddenRowsOrColumns(ExcelSheet? workbookSheet, System.Threading.CancellationToken cancellationToken) {
            if (workbookSheet == null) {
                return false;
            }

            return workbookSheet.DefaultRowsHidden || workbookSheet.GetRowDefinitions().Any(row => row.Hidden) ||
                   workbookSheet.GetColumnDefinitions(cancellationToken).Any(column => column.Hidden);
        }

        private static IReadOnlyList<string> GetExportRanges(ExcelSheetReader sheet, ExcelSheet? workbookSheet, ExcelPdfExportOptions options) {
            IReadOnlyList<string> areas = options.Uses(ExcelPdfWorksheetFeatures.PrintAreas) && workbookSheet != null
                ? workbookSheet.PageSetup.PrintAreas
                : Array.Empty<string>();
            if (areas.Count == 0) {
                string used = NormalizeA1Range(sheet.GetUsedRangeA1());
                if (workbookSheet != null && string.IsNullOrEmpty(options.EmptyCellText) && !IsBoundedWorksheetRead(options)) used = workbookSheet.TrimBlankEnd(used, options.CancellationToken);
                used = ExtendUsedRangeToMergedCells(used, workbookSheet, options);
                return new[] { PrintsGrid(workbookSheet, options) ? StartAtFirstCell(used, options) : used };
            }

            ExcelA1.TryParseRange(NormalizeA1Range(sheet.GetUsedRangeA1()), out _, out _, out int usedLastRow, out int usedLastColumn);
            var ranges = new List<string>(areas.Count);
            foreach (string area in areas) {
                options.CancellationToken.ThrowIfCancellationRequested();
                if (!workbookSheet!.TryParsePrintAreaReference(area, out ExcelReference? reference) || reference == null) {
                    throw new ArgumentException("Worksheet print area must be a valid local A1 reference: " + area, nameof(options));
                }
                int firstRow = reference.Kind == ExcelReferenceKind.WholeColumn ? 1 : Math.Min(reference.Start.Row, reference.End.Row);
                int lastRow = reference.Kind == ExcelReferenceKind.WholeColumn ? Math.Max(1, usedLastRow) : Math.Max(reference.Start.Row, reference.End.Row);
                int firstColumn = reference.Kind == ExcelReferenceKind.WholeRow ? 1 : Math.Min(reference.Start.Column, reference.End.Column);
                int lastColumn = reference.Kind == ExcelReferenceKind.WholeRow ? Math.Max(1, usedLastColumn) : Math.Max(reference.Start.Column, reference.End.Column);
                ranges.Add(ToA1Range(firstRow, firstColumn, lastRow, lastColumn));
            }
            return ranges;
        }

        private static bool PrintsGrid(ExcelSheet? sheet, ExcelPdfExportOptions options) =>
            sheet != null && sheet.Document.SourceLayout == null && options.WorksheetLayout == ExcelPdfWorksheetLayoutMode.WorksheetCanvas
            && options.Uses(ExcelPdfWorksheetFeatures.PageSetup) && !IsBoundedWorksheetRead(options)
            && sheet.ReadPrintOptions() is { PrintGridLines: true } or { PrintHeadings: true };

        /// <summary>
        /// Gridlines and headings start at cell A1, so blank rows and columns before the first value show. A value so far down
        /// that those cells would exceed the limit keeps its own range.
        /// </summary>
        private static string StartAtFirstCell(string range, ExcelPdfExportOptions options) =>
            ExcelA1.TryParseRange(NormalizeA1Range(range), out _, out _, out int lastRow, out int lastColumn)
            && (long)lastRow * lastColumn <= options.MaxMaterializedWorksheetCells ? ToA1Range(1, 1, lastRow, lastColumn) : range;

        /// <summary>
        /// Excel prints a merged cell whole when its anchor is inside the used range, even
        /// if the other cells of the merge hold no value. Grow the automatic range to the
        /// merge extents so a title merged across A1:F1 is not cut at the last value column.
        /// </summary>
        private static string ExtendUsedRangeToMergedCells(string usedRange, ExcelSheet? workbookSheet, ExcelPdfExportOptions options) {
            if (workbookSheet == null || !options.Uses(ExcelPdfWorksheetFeatures.MergedCells) || IsBoundedWorksheetRead(options) ||
                !ExcelA1.TryParseRange(NormalizeA1Range(usedRange), out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return usedRange;
            }

            int extendedLastRow = lastRow;
            int extendedLastColumn = lastColumn;
            foreach (ExcelMergedRangeInfo merged in workbookSheet.GetMergedRanges()) {
                if (merged.StartRow < firstRow || merged.StartRow > lastRow ||
                    merged.StartColumn < firstColumn || merged.StartColumn > lastColumn) {
                    continue;
                }

                extendedLastRow = Math.Max(extendedLastRow, merged.EndRow);
                extendedLastColumn = Math.Max(extendedLastColumn, merged.EndColumn);
            }

            return extendedLastRow == lastRow && extendedLastColumn == lastColumn
                ? usedRange
                : ToA1Range(firstRow, firstColumn, extendedLastRow, extendedLastColumn);
        }

        private static bool IsBoundedWorksheetRead(ExcelPdfExportOptions options) =>
            options.WorksheetRead == ExcelPdfWorksheetRead.Bounded;

        private static bool HasWorksheetPrintArea(ExcelSheet? workbookSheet, ExcelPdfExportOptions options) =>
            !string.IsNullOrWhiteSpace(GetWorksheetPrintArea(workbookSheet, options));

        private static string? GetWorksheetPrintArea(ExcelSheet? workbookSheet, ExcelPdfExportOptions options) =>
            options.Uses(ExcelPdfWorksheetFeatures.PrintAreas) && workbookSheet != null ? workbookSheet.PageSetup.PrintArea : null;

        private static SheetExportData ReadSheetExportData(WorkbookTableSource tables, ExcelSheetReader sheet, ExcelSheet? workbookSheet, string exportRange, ExcelPdfExportOptions options, PdfCore.PdfStandardFont defaultFontFamily,
            IReadOnlyDictionary<(int Row, int Column), object?>? formulaValues) {
            string normalizedRange = NormalizeA1Range(exportRange);
            ExcelA1.TryParseRange(normalizedRange, out int rangeFirstRow, out int rangeFirstColumn, out _, out int rangeLastColumn);
            bool boundedRead = IsBoundedWorksheetRead(options);
            ExcelSheet? metadataSheet = boundedRead ? null : workbookSheet;
            IReadOnlyList<ExcelTableVisual> structuredTables = ReadStructuredTableVisuals(tables, sheet.Name, options);
            RangeExportData bodyRange = ReadRangeWithPrintTitleColumns(sheet, metadataSheet, workbookSheet, normalizedRange, options, defaultFontFamily, boundedRead, formulaValues);
            object?[,] values = bodyRange.Values;
            ExcelCellStyleInfo?[,]? styles = bodyRange.Styles;
            ExcelHyperlinkInfo?[,]? hyperlinks = bodyRange.Hyperlinks;
            SheetCellReferences? cellReferences = bodyRange.CellReferences;
            MergeLayoutData? mergedCells = bodyRange.MergedCells;
            ColumnLayoutData? columnWidths = bodyRange.ColumnWidths;
            RowLayoutData? rowHeights = bodyRange.RowHeights;
            // A spreadsheet repeats only its print-title rows on later pages. The worksheet canvas
            // follows that unless the caller asks for header rows explicitly.
            int headerRows = options.HeaderRowCount
                ?? (options.WorksheetLayout == ExcelPdfWorksheetLayoutMode.WorksheetCanvas ? 0 : 1);
            if (!options.Uses(ExcelPdfWorksheetFeatures.PrintTitleRows) || metadataSheet == null) {
                return CreateSheetExportData(metadataSheet, values, styles, hyperlinks, cellReferences, mergedCells, columnWidths, rowHeights, headerRows, rangeFirstRow, structuredTables, options);
            }

            ExcelPrintTitles titles = metadataSheet.PageSetup.PrintTitles;
            if (!titles.HasRows) {
                return CreateSheetExportData(metadataSheet, values, styles, hyperlinks, cellReferences, mergedCells, columnWidths, rowHeights, headerRows, rangeFirstRow, structuredTables, options);
            }

            int firstTitleRow = titles.FirstRow!.Value;
            int lastTitleRow = titles.LastRow!.Value;
            if (firstTitleRow < rangeFirstRow) {
                int prependedLastTitleRow = Math.Min(lastTitleRow, rangeFirstRow - 1);
                string titleRange = ToA1Range(firstTitleRow, rangeFirstColumn, prependedLastTitleRow, rangeLastColumn);
                RangeExportData titleRangeData = ReadRangeWithPrintTitleColumns(sheet, metadataSheet, workbookSheet, titleRange, options, defaultFontFamily, boundedRead, formulaValues);
                int prependedRowCount = titleRangeData.Values.GetLength(0);
                int bodyRowCount = values.GetLength(0);
                int columnCount = values.GetLength(1);
                object?[,] prependedValues = PrependRows(titleRangeData.Values, values);
                ExcelCellStyleInfo?[,]? prependedStyles = PrependRows(titleRangeData.Styles, styles, prependedRowCount, bodyRowCount, columnCount);
                ExcelHyperlinkInfo?[,]? prependedHyperlinks = PrependRows(titleRangeData.Hyperlinks, hyperlinks, prependedRowCount, bodyRowCount, columnCount);
                SheetCellReferences? prependedCellReferences = SheetCellReferences.PrependRows(titleRangeData.CellReferences, cellReferences);
                MergeLayoutData? prependedMergedCells = PrependRows(titleRangeData.MergedCells, mergedCells, prependedRowCount, bodyRowCount, columnCount);
                RowLayoutData? prependedRowHeights = PrependRows(titleRangeData.RowHeights, rowHeights, prependedRowCount, bodyRowCount);
                int overlappingTitleRows = lastTitleRow >= rangeFirstRow
                    ? Math.Min(bodyRowCount, lastTitleRow - rangeFirstRow + 1)
                    : 0;
                return CreateSheetExportData(
                    metadataSheet,
                    prependedValues,
                    prependedStyles,
                    prependedHyperlinks,
                    prependedCellReferences,
                    prependedMergedCells,
                    columnWidths,
                    prependedRowHeights,
                    Math.Max(headerRows, prependedRowCount + overlappingTitleRows),
                    rangeFirstRow,
                    structuredTables,
                    options);
            }

            if (firstTitleRow <= rangeFirstRow && lastTitleRow >= rangeFirstRow) {
                int titleRowsInsideRange = Math.Min(values.GetLength(0), lastTitleRow - rangeFirstRow + 1);
                headerRows = Math.Max(headerRows, titleRowsInsideRange);
            }

            return CreateSheetExportData(metadataSheet, values, styles, hyperlinks, cellReferences, mergedCells, columnWidths, rowHeights, headerRows, rangeFirstRow, structuredTables, options);
        }

        private static SheetExportData CreateSheetExportData(ExcelSheet? workbookSheet, object?[,] values, ExcelCellStyleInfo?[,]? styles, ExcelHyperlinkInfo?[,]? hyperlinks, SheetCellReferences? cellReferences, MergeLayoutData? mergedCells, ColumnLayoutData? columnWidths, RowLayoutData? rowHeights, int headerRows, int firstBodyRowNumber, IReadOnlyList<ExcelTableVisual> structuredTables, ExcelPdfExportOptions options) {
            ConditionalFillData? conditionalFills = ReadConditionalFillData(
                workbookSheet,
                values,
                ref styles,
                cellReferences,
                options);

            IReadOnlyList<int> titleColumns = GetPrintTitleColumnIndexes(workbookSheet, cellReferences, options);
            IReadOnlyList<int> titleRows = GetPrintTitleRowIndexes(workbookSheet, cellReferences, options);
            return new SheetExportData(values, styles, hyperlinks, cellReferences, mergedCells, columnWidths, rowHeights, headerRows, firstBodyRowNumber, structuredTables, conditionalFills, titleColumns, titleRows);
        }

        /// <summary>Calculates the formulas in the exported ranges that store no result, once for the cells and for the heights of their rows.</summary>
        private static IReadOnlyDictionary<(int Row, int Column), object?>? CalculateFormulaValues(ExcelSheet? sheet,
            IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges) => sheet == null || ranges.Count == 0 ? null
                : sheet.EvaluateUncachedFormulaDisplayValues(ranges).Values;

        /// <summary>
        /// The reader returns a formula's text when the workbook stores no cached result.
        /// Excel shows the calculated value instead, so evaluate supported formulas here
        /// without changing the workbook, and report the ones that cannot be calculated.
        /// </summary>
        private static void ApplyUncachedFormulaValues(ExcelSheet? metadataSheet, string normalizedRange, object?[,] values, ExcelPdfExportOptions options,
            IReadOnlyDictionary<(int Row, int Column), object?>? formulaValues) {
            if (metadataSheet == null || formulaValues == null || values.Length == 0 ||
                !ExcelA1.TryParseRange(normalizedRange, out int firstRow, out int firstColumn, out _, out _)) {
                return;
            }

            var unsupported = new List<string>();
            foreach (KeyValuePair<(int Row, int Column), object?> entry in formulaValues) {
                int row = entry.Key.Row - firstRow;
                int column = entry.Key.Column - firstColumn;
                if (row >= 0 && column >= 0 && row < values.GetLength(0) && column < values.GetLength(1)) {
                    values[row, column] = entry.Value;
                    // The calculator leaves out only the results it could not find.
                    if (entry.Value == null) unsupported.Add(ExcelA1.CellReference(entry.Key.Row, entry.Key.Column));
                }
            }

            if (unsupported.Count > 0) {
                AddWarning(
                    options,
                    metadataSheet.Name,
                    "formula-not-calculated",
                    $"{unsupported.Count.ToString(CultureInfo.InvariantCulture)} formula cell(s) have no cached result and use functions the built-in calculator does not support; they were exported blank. Recalculate and save the workbook in a spreadsheet application to include their values. First cell: {unsupported[0]}.",
                    OfficeConversionLossKind.Omission);
            }
        }

        private static RangeExportData ReadRangeExportData(ExcelSheetReader sheet, ExcelSheet? metadataSheet, ExcelSheet? styleSheet, string normalizedRange, ExcelPdfExportOptions options, PdfCore.PdfStandardFont defaultFontFamily, bool boundedRead,
            IReadOnlyDictionary<(int Row, int Column), object?>? formulaValues) {
            object?[,] rawValues = sheet.ReadRange(normalizedRange);
            ApplyUncachedFormulaValues(metadataSheet, normalizedRange, rawValues, options, formulaValues);
            VisibilityLayoutData? visibility = ReadVisibilityLayoutData(
                metadataSheet,
                normalizedRange,
                rawValues.GetLength(0),
                rawValues.GetLength(1),
                options.Uses(ExcelPdfWorksheetFeatures.HiddenRowsAndColumns),
                options.CancellationToken);
            object?[,] values = FilterValues(rawValues, visibility);
            int rowCount = values.GetLength(0);
            int columnCount = values.GetLength(1);
            SheetCellReferences? cellReferences = ReadCellReferenceData(
                normalizedRange,
                rowCount,
                columnCount,
                visibility);
            ExcelCellStyleInfo?[,]? styles = ReadCellStyleData(
                styleSheet,
                sheet,
                normalizedRange,
                rowCount,
                columnCount,
                options.Uses(ExcelPdfWorksheetFeatures.CellStyles),
                defaultFontFamily,
                boundedRead,
                visibility);
            ExcelHyperlinkInfo?[,]? hyperlinks = ReadHyperlinkData(
                metadataSheet,
                normalizedRange,
                rowCount,
                columnCount,
                options.Uses(ExcelPdfWorksheetFeatures.Hyperlinks),
                visibility);
            MergeLayoutData? mergedCells = ReadMergeLayoutData(
                metadataSheet,
                normalizedRange,
                rowCount,
                columnCount,
                options.Uses(ExcelPdfWorksheetFeatures.MergedCells),
                visibility);
            ColumnLayoutData? columnWidths = ReadColumnLayoutData(
                metadataSheet,
                normalizedRange,
                columnCount,
                options.Uses(ExcelPdfWorksheetFeatures.ColumnWidths),
                options.CancellationToken,
                visibility);
            RowLayoutData? rowHeights = ReadRowLayoutData(
                metadataSheet,
                normalizedRange,
                rowCount,
                options.Uses(ExcelPdfWorksheetFeatures.RowHeights),
                visibility);

            return new RangeExportData(values, styles, hyperlinks, cellReferences, mergedCells, columnWidths, rowHeights);
        }

    }
}
