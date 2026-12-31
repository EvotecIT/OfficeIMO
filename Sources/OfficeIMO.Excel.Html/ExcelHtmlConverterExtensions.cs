using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Html;

namespace OfficeIMO.Excel.Html;

/// <summary>
/// Extension methods enabling HTML conversions for OfficeIMO Excel documents.
/// </summary>
public static partial class ExcelHtmlConverterExtensions {
    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this ExcelDocument workbook, ExcelHtmlExportOptions? options = null) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => ConvertToHtmlWithEvidenceCore(workbook, options));

    private static HtmlTextConversionResult ConvertToHtmlWithEvidenceCore(ExcelDocument workbook, ExcelHtmlExportOptions? options) {
        ArgumentNullException.ThrowIfNull(workbook);
        ExcelHtmlExportOptions operation = ExcelHtmlExportOptions.CreateEffective(options);
        var diagnostics = new List<HtmlDiagnostic>();
        if (operation.ExportProfile == ExcelHtmlExportProfile.SemanticTables) {
            ReportNamedTableLoss(workbook.GetTables(), diagnostics);
        }
        string html = operation.ExportProfile == ExcelHtmlExportProfile.VisualReview
            ? ConvertWorkbookVisual(workbook, operation, diagnostics)
            : ConvertWorkbookSemantic(workbook, operation, diagnostics);
        return new HtmlTextConversionResult(html, diagnostics);
    }

    internal static HtmlTextConversionResult ConvertToHtmlWithEvidence(this ExcelSheet sheet, ExcelHtmlExportOptions? options = null) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => ConvertToHtmlWithEvidenceCore(sheet, options));

    private static HtmlTextConversionResult ConvertToHtmlWithEvidenceCore(ExcelSheet sheet, ExcelHtmlExportOptions? options) {
        ArgumentNullException.ThrowIfNull(sheet);
        ExcelHtmlExportOptions operation = ExcelHtmlExportOptions.CreateEffective(options);
        var diagnostics = new List<HtmlDiagnostic>();
        ReportNamedTableLoss(sheet.GetTables(), diagnostics);
        string html = operation.ExportProfile == ExcelHtmlExportProfile.VisualReview
            ? ConvertSheetVisual(sheet, operation, diagnostics)
            : ConvertSheetSemantic(sheet, operation, diagnostics);
        return new HtmlTextConversionResult(html, diagnostics);
    }

    private static string ConvertWorkbookSemantic(ExcelDocument workbook, ExcelHtmlExportOptions options, IList<HtmlDiagnostic> diagnostics) {
        var body = new StringBuilder();
        body.Append("<main class=\"officeimo-document\"");
        OfficeHtmlSemanticEnvelope.AppendRootAttributes(body, "excel", GetProfileName(options));
        body.Append('>');
        AppendHeading(body, options, GetWorkbookTitle(workbook, options, "Excel Workbook"));
        foreach (ExcelSheet sheet in workbook.Sheets) {
            AppendSheetTable(body, sheet, options, diagnostics);
        }
        ReportChartSheets(workbook, diagnostics);

        body.Append("</main>");
        return Wrap(body.ToString(), options, GetWorkbookTitle(workbook, options, "Excel Workbook"));
    }

    private static string ConvertSheetSemantic(ExcelSheet sheet, ExcelHtmlExportOptions options, IList<HtmlDiagnostic> diagnostics) {
        var body = new StringBuilder();
        body.Append("<main class=\"officeimo-document\"");
        OfficeHtmlSemanticEnvelope.AppendRootAttributes(body, "excel", GetProfileName(options));
        body.Append('>');
        AppendSheetTable(body, sheet, options, diagnostics);
        body.Append("</main>");
        return Wrap(body.ToString(), options, GetTitle(options, sheet.Name));
    }

    private static string ConvertWorkbookVisual(ExcelDocument workbook, ExcelHtmlExportOptions options, IList<HtmlDiagnostic> diagnostics) {
        var body = new StringBuilder();
        body.Append("<main class=\"officeimo-document\"");
        OfficeHtmlSemanticEnvelope.AppendRootAttributes(body, "excel", GetProfileName(options));
        body.Append('>');
        AppendHeading(body, options, GetWorkbookTitle(workbook, options, "Excel Visual Review"));
        ExcelImageExportOptions visualOptions = options.VisualOptions.Clone();
        visualOptions.Format = OfficeImageExportFormat.Svg;
        visualOptions.Culture = options.Culture ?? visualOptions.Culture;
        Dictionary<string, ExcelSheet> sheetsByName = workbook.Sheets.ToDictionary(sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);
        var reportedTableSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int svgIndex = 0;
        foreach (OfficeImageExportResult result in workbook.ToImages(visualOptions)) {
            sheetsByName.TryGetValue(result.Name ?? string.Empty, out ExcelSheet? sheet);
            AppendSvgResult(body, result, CreateSvgNamespacePrefix(result, ++svgIndex), HasHeaderFooterPictures(sheet), diagnostics);
            if (sheet != null) {
                if (reportedTableSheets.Add(sheet.Name)) {
                    ReportNamedTableLoss(sheet.GetTables(), diagnostics);
                    AppendHeaderFooterInventory(body, sheet);
                }
                AppendVisualCommentInventory(body, sheet.GetDisplayedComments());
                if (options.IncludePivotInventory) AppendPivotInventory(body, sheet.GetPivotTables(), diagnostics);
            }
        }

        body.Append("</main>");
        return Wrap(body.ToString(), options, GetWorkbookTitle(workbook, options, "Excel Visual Review"));
    }

    private static string ConvertSheetVisual(ExcelSheet sheet, ExcelHtmlExportOptions options, IList<HtmlDiagnostic> diagnostics) {
        var body = new StringBuilder();
        body.Append("<main class=\"officeimo-document\"");
        OfficeHtmlSemanticEnvelope.AppendRootAttributes(body, "excel", GetProfileName(options));
        body.Append('>');
        AppendHeading(body, options, GetTitle(options, sheet.Name));
        ExcelImageExportOptions visualOptions = options.VisualOptions.Clone();
        visualOptions.Format = OfficeImageExportFormat.Svg;
        visualOptions.Culture = options.Culture ?? visualOptions.Culture;
        visualOptions.PageSelector = null;
        AppendSvgResult(body, sheet.ToImage(visualOptions), "officeimo-sheet-svg-1-", HasHeaderFooterPictures(sheet), diagnostics);
        AppendHeaderFooterInventory(body, sheet);
        AppendVisualCommentInventory(body, sheet.GetDisplayedComments());
        if (options.IncludePivotInventory) AppendPivotInventory(body, sheet.GetPivotTables(), diagnostics);
        body.Append("</main>");
        return Wrap(body.ToString(), options, GetTitle(options, sheet.Name));
    }

    private static void AppendSheetTable(StringBuilder body, ExcelSheet sheet, ExcelHtmlExportOptions options,
        IList<HtmlDiagnostic> diagnostics) {
        int rowLimit = options.MaxRowsPerSheet ?? ExcelHtmlExportOptions.DefaultMaxRowsPerSheet;
        int columnLimit = options.MaxColumnsPerSheet ?? ExcelHtmlExportOptions.DefaultMaxColumnsPerSheet;
        IReadOnlyList<ExcelMergedRangeInfo> mergedRanges = sheet.GetMergedRanges(options.MaxMergedRangesPerSheet,
            nameof(options.MaxMergedRangesPerSheet));
        string reportedUsedRange = sheet.UsedRange.Address;
        bool isEmptyDefaultRange = mergedRanges.Count == 0
            && (string.Equals(reportedUsedRange, "A1", StringComparison.OrdinalIgnoreCase)
                || string.Equals(reportedUsedRange, "A1:A1", StringComparison.OrdinalIgnoreCase))
            && !sheet.TryGetCellText(1, 1, out _);
        string usedRange = ExpandUsedRangeForMerges(
            sheet,
            reportedUsedRange,
            mergedRanges,
            rowLimit,
            columnLimit,
            options.MaxCellsPerSheet);
        body.Append("<section class=\"officeimo-sheet\" data-officeimo-sheet=\"")
            .Append(OfficeHtmlText.EscapeAttribute(sheet.Name))
            .Append("\" data-officeimo-range=\"")
            .Append(OfficeHtmlText.EscapeAttribute(usedRange))
            .Append('"');
        AppendSheetVisibilityAttribute(body, sheet);
        bool includeSheetHeading = options.SheetHeadings == OfficeHeadingMode.Include;
        if (!includeSheetHeading) body.Append(" aria-label=\"").Append(OfficeHtmlText.EscapeAttribute(sheet.Name)).Append('"');
        body.Append('>');
        if (includeSheetHeading) body.Append("<h2>").Append(OfficeHtmlText.Escape(sheet.Name)).Append("</h2>");

        ParseUsedRange(usedRange, out int firstRow, out int firstColumn, out int rowCount, out int columnCount);
        int maxColumns = Math.Min(Math.Min(columnCount, columnLimit), options.MaxCellsPerSheet);
        int maxRows = Math.Min(rowCount, rowLimit);
        if (maxColumns > 0 && (long)maxRows * maxColumns > options.MaxCellsPerSheet) {
            maxRows = Math.Min(maxRows, Math.Max(1, options.MaxCellsPerSheet / maxColumns));
        }
        if (options.IncludeCellPresentation && maxRows == rowCount) {
            // Rows below the data that hold neither values nor formatting stretch the used range and
            // show as an empty grid. Formatted empty cells stay, so templates keep their styling.
            while (maxRows > 1) {
                int lastRow = firstRow + maxRows - 1;
                if (mergedRanges.Any(range => range.StartRow <= lastRow && range.EndRow >= lastRow)
                    || !IsBlankBand(sheet, lastRow, firstColumn, 1, maxColumns)) break;
                maxRows--;
                rowCount--;
            }
        }

        if (options.IncludeCellPresentation && maxColumns == columnCount) {
            while (maxColumns > 1) {
                int lastColumn = firstColumn + maxColumns - 1;
                if (mergedRanges.Any(range => range.StartColumn <= lastColumn && range.EndColumn >= lastColumn)
                    || !IsBlankBand(sheet, firstRow, lastColumn, maxRows, 1)) break;
                maxColumns--;
                columnCount--;
            }
        }

        ExcelMergeExportMap mergeMap = BuildMergeExportMap(mergedRanges, firstRow, firstColumn, maxRows, maxColumns);
        if (rowCount == 0 || columnCount == 0 || maxRows == 0 || maxColumns == 0 || (!SheetHasUsedCells(sheet, firstRow, firstColumn, maxRows, maxColumns) && mergeMap.Count == 0)) {
            body.Append(isEmptyDefaultRange
                ? "<p class=\"officeimo-muted\">No used cells.</p>"
                : "<p class=\"officeimo-muted\">No cells within export limits.</p>");
            AppendSheetTruncationDiagnostics(body, sheet.Name, maxRows, rowCount, maxColumns, columnCount, diagnostics);
            AppendSheetFeatureInventory(body, sheet, GetFeatureInventoryWindow(firstRow, maxRows, rowCount), options, diagnostics);
            body.Append("</section>");
            return;
        }

        bool firstRowIsHeader = options.HeaderMode == ExcelHtmlHeaderMode.FirstRow;
        body.Append(options.IncludeCellPresentation
            ? "<table class=\"officeimo-table\" style=\"border-collapse:collapse\">"
            : "<table class=\"officeimo-table\">");
        if (firstRowIsHeader) {
            body.Append("<thead>");
        } else {
            body.Append("<tbody>");
        }

        var fidelityDiagnostics = new CellFidelityDiagnostics(sheet.Name);
        SemanticCellPresentation? presentation = options.IncludeCellPresentation
            ? SemanticCellPresentation.TryCreate(sheet, firstRow, firstColumn, maxRows, maxColumns, diagnostics, options.Culture)
            : null;
        // A first row that the sheet itself styles (a filled band or a merged title) keeps that
        // look; a plain first row keeps the theme's header band.
        bool firstRowIsStyledBySheet = false;
        if (presentation != null && firstRowIsHeader) {
            ExcelMergeExportRowCursor probe = mergeMap.CreateRowCursor();
            probe.MoveToRow(firstRow);
            for (int column = 0; column < maxColumns && !firstRowIsStyledBySheet; column++) {
                int cellColumn = firstColumn + column;
                firstRowIsStyledBySheet = probe.TryGetOrigin(cellColumn, out _)
                    || (presentation.TryGetCell(firstRow, cellColumn, out ExcelVisualCell probeCell) && ResolveCellFillHex(probeCell.Style) != null);
            }
        }

        ExcelMergeExportRowCursor mergeCursor = mergeMap.CreateRowCursor();
        for (int row = 0; row < maxRows; row++) {
            if (row == 1 && firstRowIsHeader) {
                body.Append("</thead><tbody>");
            }

            body.Append("<tr>");
            mergeCursor.MoveToRow(firstRow + row);
            for (int column = 0; column < maxColumns; column++) {
                string tag = firstRowIsHeader && row == 0 ? "th" : "td";
                int cellRow = firstRow + row;
                int cellColumn = firstColumn + column;
                if (mergeCursor.IsCoveredCell(cellColumn)) {
                    continue;
                }
                bool isMergedCell = mergeCursor.TryGetOrigin(cellColumn, out ExcelMergeExportRange merge);

                bool hasSnapshot = sheet.TryGetCellValueSnapshot(cellRow, cellColumn, out ExcelNativeCellValueInfo? snapshot) && snapshot != null;
                string cellText = ReadCellText(sheet, cellRow, cellColumn, options.EmptyCellText);
                // The text without the export culture, which the typed value attributes are written from.
                string? invariantText = null;
                ExcelCellStyleInfo cellStyle;
                string? boxCss = null;
                if (presentation != null && presentation.TryGetCell(cellRow, cellColumn, out ExcelVisualCell visualCell)) {
                    cellStyle = visualCell.Style;
                    if (!string.IsNullOrEmpty(visualCell.Text)) {
                        cellText = visualCell.Text;
                        invariantText = visualCell.RuleText;
                    }
                    if (visualCell.ValueKind == ExcelVisualCellValueKind.Boolean) {
                        cellText = cellText is "1" or "true" or "True" ? "TRUE" : cellText is "0" or "false" or "False" ? "FALSE" : cellText;
                    }
                    presentation.TryGetDataBar(cellRow, cellColumn, out ExcelVisualConditionalDataBar dataBar);
                    boxCss = CreateCellBoxCss(cellStyle, visualCell.ValueKind, dataBar);
                    bool hasFill = ResolveCellFillHex(cellStyle) != null;
                    // An unfilled first-row cell keeps the sheet's own look instead of the theme's header band,
                    // so a worksheet title row does not turn into a grey bar.
                    if (tag == "th" && !hasFill && firstRowIsStyledBySheet) boxCss = boxCss == null ? "background-color:transparent" : boxCss + ";background-color:transparent";
                } else {
                    cellStyle = sheet.Cell(cellRow, cellColumn).GetStyle();
                    if (options.IncludeCellPresentation && isMergedCell) cellStyle = ResolveFallbackMergedBorder(sheet, merge, cellStyle, diagnostics);
                    if (options.IncludeCellPresentation) {
                        boxCss = CreateCellBoxCss(cellStyle, null, null);
                        // Sheets too large for the visual snapshot still follow the export culture.
                        if (options.Culture != null && (snapshot?.OpenXmlType == ExcelCellValueType.Date ||
                            snapshot?.Kind is ExcelCellValueKind.Number or ExcelCellValueKind.DateTime or ExcelCellValueKind.Formula)) {
                            invariantText = cellText;
                            cellText = sheet.GetCellFormattedText(cellRow, cellColumn, options.Culture);
                        }
                    }
                }
                if (options.IncludeCellPresentation && invariantText == null) {
                    string formattedText = ApplyTextFormat(cellText, snapshot, cellStyle.NumberFormatCode);
                    if (!ReferenceEquals(formattedText, cellText)) {
                        invariantText = cellText;
                        cellText = formattedText;
                    }
                }
                if (options.IncludeCellPresentation) {
                    ReportCssBorderFidelity(cellStyle.Border, cellRow, cellColumn, fidelityDiagnostics);
                    ReportCssFillFidelity(cellStyle, cellRow, cellColumn, fidelityDiagnostics);
                }
                IReadOnlyList<ExcelRichTextRun> richTextRuns = sheet.GetRichText(cellRow, cellColumn);
                // What a run leaves out is compared with the cell's own font, not with the font of a table header.
                if (richTextRuns.Count > 0) richTextRuns = sheet.GetDisplayRichText(cellRow, cellColumn, sheet.Cell(cellRow, cellColumn).GetStyle());
                body.Append('<').Append(tag)
                    .Append(" data-officeimo-cell=\"")
                    .Append(OfficeHtmlText.EscapeAttribute(ExcelA1.CellReference(cellRow, cellColumn)))
                    .Append('"');
                if (isMergedCell) {
                    AppendMergeAttributes(body, merge);
                }

                if (tag == "th") {
                    body.Append(" scope=\"col\"");
                }

                bool splitCellDecorations = AppendExcelTextStyleAttributes(body, cellStyle, includeDecorations: richTextRuns.Count == 0, boxCss, (options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None));

                if (hasSnapshot) {
                    ExcelNativeCellValueInfo cellSnapshot = snapshot!;
                    body.Append(" data-officeimo-value-kind=\"")
                        .Append(OfficeHtmlText.EscapeAttribute(ToHtmlValueKind(cellSnapshot, invariantText ?? cellText)))
                        .Append("\" data-officeimo-value=\"")
                        .Append(OfficeHtmlText.EscapeAttribute(ToHtmlRawValue(cellSnapshot, invariantText ?? cellText)))
                        .Append('"');
                } else {
                    body.Append(" data-officeimo-empty=\"true\"");
                }

                body.Append('>');
                if (richTextRuns.Count > 0) {
                    // The number format can put words before and after the runs.
                    string runText = string.Concat(richTextRuns.Select(run => run.Text));
                    int runStart = runText.Length > 0 && cellText.Length > runText.Length ? cellText.IndexOf(runText, StringComparison.Ordinal) : -1;
                    if (runStart > 0) body.Append(OfficeHtmlText.Escape(cellText.Substring(0, runStart)));
                    // A format without a text placeholder shows its own words instead of the text.
                    bool replaced = runStart < 0 && cellText != runText
                        && OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.AddsTextLiterals(cellStyle.NumberFormatCode);
                    if (replaced) body.Append(OfficeHtmlText.Escape(cellText));
                    else foreach (ExcelRichTextRun run in richTextRuns) {
                        body.Append("<span");
                        bool splitRunDecorations = AppendExcelTextStyleAttributes(body, run, cellStyle);
                        body.Append('>');
                        if (splitRunDecorations) AppendIndependentExcelStrike(body, run.Text);
                        else body.Append(OfficeHtmlText.Escape(run.Text));
                        body.Append("</span>");
                    }
                    if (runStart >= 0) body.Append(OfficeHtmlText.Escape(cellText.Substring(runStart + runText.Length)));
                } else {
                    bool scriptedCell = cellStyle.Baseline is OfficeTextBaseline.Superscript
                        or OfficeTextBaseline.Subscript;
                    if (scriptedCell) {
                        body.Append(cellStyle.Baseline == OfficeTextBaseline.Superscript ? "<sup>" : "<sub>");
                    }
                    if (splitCellDecorations) AppendIndependentExcelStrike(body, cellText);
                    else body.Append(OfficeHtmlText.Escape(cellText));
                    if (scriptedCell) {
                        body.Append(cellStyle.Baseline == OfficeTextBaseline.Superscript ? "</sup>" : "</sub>");
                    }
                }
                body.Append("</").Append(tag).Append('>');
            }

            body.Append("</tr>");
        }

        body.Append(firstRowIsHeader && maxRows == 1 ? "</thead></table>" : "</tbody></table>");
        fidelityDiagnostics.AppendTo(diagnostics);
        AppendSheetTruncationDiagnostics(body, sheet.Name, maxRows, rowCount, maxColumns, columnCount, diagnostics);

        AppendSheetFeatureInventory(body, sheet, GetFeatureInventoryWindow(firstRow, maxRows, rowCount), options, diagnostics);
        body.Append("</section>");
    }

    private static void AppendSheetTruncationDiagnostics(
        StringBuilder body,
        string sheetName,
        int exportedRows,
        int totalRows,
        int exportedColumns,
        int totalColumns,
        IList<HtmlDiagnostic> diagnostics) {
        if (exportedColumns < totalColumns) {
            diagnostics.Add(new HtmlDiagnostic(
                "OfficeIMO.Excel.Html",
                HtmlConversionDiagnosticCodes.ContentOmitted,
                "Worksheet '" + sheetName + "' exported " + exportedColumns.ToString(CultureInfo.InvariantCulture) + " of " + totalColumns.ToString(CultureInfo.InvariantCulture) + " used columns.",
                OfficeDiagnosticSeverity.Warning,
                "excel:sheet:" + sheetName + ":columns",
                lossKind: OfficeConversionLossKind.Omission));
            body.Append("<p class=\"officeimo-diagnostic\">Columns truncated: ")
                .Append(exportedColumns.ToString(CultureInfo.InvariantCulture))
                .Append(" of ")
                .Append(totalColumns.ToString(CultureInfo.InvariantCulture))
                .Append(" exported.</p>");
        }
        if (exportedRows < totalRows) {
            diagnostics.Add(new HtmlDiagnostic(
                "OfficeIMO.Excel.Html",
                HtmlConversionDiagnosticCodes.ContentOmitted,
                "Worksheet '" + sheetName + "' exported " + exportedRows.ToString(CultureInfo.InvariantCulture) + " of " + totalRows.ToString(CultureInfo.InvariantCulture) + " used rows.",
                OfficeDiagnosticSeverity.Warning,
                "excel:sheet:" + sheetName + ":rows",
                lossKind: OfficeConversionLossKind.Omission));
            body.Append("<p class=\"officeimo-diagnostic\">Rows truncated: ")
                .Append(exportedRows.ToString(CultureInfo.InvariantCulture))
                .Append(" of ")
                .Append(totalRows.ToString(CultureInfo.InvariantCulture))
                .Append(" exported.</p>");
        }
    }

    private static bool IsBlankBand(ExcelSheet sheet, int firstRow, int firstColumn, int rowCount, int columnCount) {
        if (SheetHasUsedCells(sheet, firstRow, firstColumn, rowCount, columnCount)) return false;
        for (int row = 0; row < rowCount; row++) {
            for (int column = 0; column < columnCount; column++) {
                if (sheet.Cell(firstRow + row, firstColumn + column).GetStyle().StyleIndex != 0U) return false;
            }
        }

        return true;
    }

    private static bool SheetHasUsedCells(ExcelSheet sheet, int firstRow, int firstColumn, int rowCount, int columnCount) {
        for (int row = 0; row < rowCount; row++) {
            for (int column = 0; column < columnCount; column++) {
                if (sheet.TryGetCellValueSnapshot(firstRow + row, firstColumn + column, out _)) {
                    return true;
                }
            }
        }

        return false;
    }

    private static void AppendSheetFeatureInventory(StringBuilder body, ExcelSheet sheet, ExportedRowWindow? rowWindow,
        ExcelHtmlExportOptions options, IList<HtmlDiagnostic> diagnostics) {
        if (options.IncludeFormulaInventory) AppendFormulaInventory(body, FilterFormulas(sheet.GetFormulaCells(), rowWindow));
        AppendCommentInventory(body, FilterComments(sheet.GetDisplayedComments(), rowWindow));
        AppendChartInventory(body, FilterCharts(sheet.DrawnCharts, rowWindow), options, diagnostics);
        AppendImageInventory(body, FilterImages(sheet.Images, rowWindow), options.IncludeObjectMetadata, diagnostics);
        AppendObjectInventory(body, sheet, rowWindow);
        if (options.IncludePivotInventory) AppendPivotInventory(body, sheet.GetPivotTables(), diagnostics);
        AppendShapeInventory(body, sheet, rowWindow);
        AppendHeaderFooterInventory(body, sheet);
        ReportTextNotShown(sheet, diagnostics, rowWindow is { } window ? window.ContainsRow : null);
    }

    private static ExportedRowWindow? GetFeatureInventoryWindow(int firstRow, int exportedRows, int totalRows) =>
        exportedRows < totalRows ? new ExportedRowWindow(firstRow, exportedRows) : null;

    private static IReadOnlyList<ExcelFormulaCellInfo> FilterFormulas(IReadOnlyList<ExcelFormulaCellInfo> formulas, ExportedRowWindow? rowWindow) {
        if (rowWindow == null || formulas.Count == 0) {
            return formulas;
        }

        return formulas.Where(formula => rowWindow.Value.ContainsCellReference(formula.CellReference)).ToList();
    }

    private static IReadOnlyList<ExcelCommentInfo> FilterComments(IReadOnlyList<ExcelCommentInfo> comments, ExportedRowWindow? rowWindow) {
        if (rowWindow == null || comments.Count == 0) {
            return comments;
        }

        return comments.Where(comment => rowWindow.Value.ContainsRow(comment.Row)).ToList();
    }

    private static IEnumerable<ExcelChart> FilterCharts(IEnumerable<ExcelChart> charts, ExportedRowWindow? rowWindow) {
        if (rowWindow == null) {
            return charts;
        }

        return charts.Where(chart => !chart.TryGetSnapshot(out ExcelChartInfo snapshot) || rowWindow.Value.ContainsRow(snapshot.RowIndex));
    }

    private static IEnumerable<ExcelImage> FilterImages(IEnumerable<ExcelImage> images, ExportedRowWindow? rowWindow) {
        if (rowWindow == null) {
            return images;
        }

        return images.Where(image => !image.HasAbsoluteAnchor && rowWindow.Value.ContainsRow(image.RowIndex));
    }

    private static void AppendFormulaInventory(StringBuilder body, IReadOnlyList<ExcelFormulaCellInfo> formulas) {
        if (formulas.Count == 0) {
            return;
        }

        body.Append("<section class=\"officeimo-feature officeimo-formulas\"><h3>Formulas</h3><ul class=\"officeimo-feature-list\">");
        foreach (ExcelFormulaCellInfo formula in formulas) {
            body.Append("<li class=\"officeimo-feature-item\" data-officeimo-cell=\"")
                .Append(OfficeHtmlText.EscapeAttribute(formula.CellReference))
                .Append("\"><span class=\"officeimo-feature-label\">")
                .Append(OfficeHtmlText.Escape(formula.CellReference))
                .Append("</span><code>")
                .Append(OfficeHtmlText.Escape(formula.Formula))
                .Append("</code>");
            if (formula.HasCachedValue) {
                body.Append("<div class=\"officeimo-feature-meta\">Cached value: ")
                    .Append(OfficeHtmlText.Escape(formula.CachedValue ?? string.Empty))
                    .Append("</div>");
            }

            if (formula.Dependencies.Count > 0) {
                body.Append("<div class=\"officeimo-feature-meta\">Dependencies: ")
                    .Append(OfficeHtmlText.Escape(string.Join(", ", formula.Dependencies)))
                    .Append("</div>");
            }

            body.Append("</li>");
        }

        body.Append("</ul></section>");
    }

    private static void AppendCommentInventory(StringBuilder body, IReadOnlyList<ExcelCommentInfo> comments) {
        if (comments.Count == 0) {
            return;
        }

        body.Append("<section class=\"officeimo-feature officeimo-comments\"><h3>Comments</h3><ul class=\"officeimo-feature-list\">");
        foreach (ExcelCommentInfo comment in comments) {
            body.Append("<li class=\"officeimo-feature-item\" data-officeimo-cell=\"")
                .Append(OfficeHtmlText.EscapeAttribute(comment.CellReference))
                .Append("\"><span class=\"officeimo-feature-label\">")
                .Append(OfficeHtmlText.Escape(comment.CellReference))
                .Append("</span><p>")
                .Append(OfficeHtmlText.Escape(comment.Text))
                .Append("</p>");
            if (!string.IsNullOrWhiteSpace(comment.Author)) {
                body.Append("<div class=\"officeimo-feature-meta\">Author: ")
                    .Append(OfficeHtmlText.Escape(comment.Author!))
                    .Append("</div>");
            }

            body.Append("</li>");
        }

        body.Append("</ul></section>");
    }

    private static void AppendVisualCommentInventory(StringBuilder body, IReadOnlyList<ExcelCommentInfo> comments) {
        if (comments.Count == 0) {
            return;
        }

        body.Append("<section class=\"officeimo-feature officeimo-comments officeimo-visual-comments\" data-officeimo-visual-proof=\"comment-callout\"><h3>Visible comments</h3><ul class=\"officeimo-feature-list\">");
        foreach (ExcelCommentInfo comment in comments) {
            body.Append("<li class=\"officeimo-feature-item\" data-officeimo-cell=\"")
                .Append(OfficeHtmlText.EscapeAttribute(comment.CellReference))
                .Append("\"><span class=\"officeimo-feature-label\">")
                .Append(OfficeHtmlText.Escape(comment.CellReference))
                .Append("</span><p>")
                .Append(OfficeHtmlText.Escape(comment.Text))
                .Append("</p>");
            if (!string.IsNullOrWhiteSpace(comment.Author)) {
                body.Append("<div class=\"officeimo-feature-meta\">Author: ")
                    .Append(OfficeHtmlText.Escape(comment.Author!))
                    .Append("</div>");
            }

            body.Append("</li>");
        }

        body.Append("</ul></section>");
    }

    private static void AppendChartInventory(StringBuilder body, IEnumerable<ExcelChart> charts,
        ExcelHtmlExportOptions options, IList<HtmlDiagnostic> diagnostics) {
        List<ExcelChart> chartList = charts.ToList();
        if (chartList.Count == 0) {
            return;
        }

        body.Append("<section class=\"officeimo-feature officeimo-charts\"><h3>Charts</h3><ul class=\"officeimo-feature-list\">");
        foreach (ExcelChart chart in chartList) {
            string label = string.IsNullOrWhiteSpace(chart.Title)
                ? string.IsNullOrWhiteSpace(chart.Name) ? "Chart" : chart.Name
                : chart.Title!;
            bool hasSnapshot = chart.TryGetSnapshot(out ExcelChartInfo snapshot);
            body.Append("<li class=\"officeimo-feature-item\" data-officeimo-layer-kind=\"chart\" data-officeimo-layer-index=\"")
                .Append(chart.DrawingOrder.ToString(CultureInfo.InvariantCulture))
                .Append("\" data-officeimo-chart-type=\"")
                .Append(OfficeHtmlText.EscapeAttribute(OfficeIMO.Internal.OfficeChartTypeName.Format(chart.ChartType)))
                .Append('"');
            if (hasSnapshot) {
                AppendDataAttribute(body, "data-officeimo-row", snapshot.RowIndex);
                AppendDataAttribute(body, "data-officeimo-column", snapshot.ColumnIndex);
                AppendDataAttribute(body, "data-officeimo-width", snapshot.Width.ToPixels());
                body.Append(" data-officeimo-width-emu=\"").Append(snapshot.Width.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
                AppendDataAttribute(body, "data-officeimo-height", snapshot.Height.ToPixels());
                body.Append(" data-officeimo-height-emu=\"").Append(snapshot.Height.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
            }

            body.Append('>');
            bool renderedChart = options.IncludeCharts && AppendChartSvg(body, chart, label, options.Culture, diagnostics);
            // The drawn chart shows its own title; the label stays in the markup for round trips.
            body.Append(renderedChart ? "<span class=\"officeimo-feature-label\" hidden>" : "<span class=\"officeimo-feature-label\">")
                .Append(OfficeHtmlText.Escape(label))
                .Append("</span>");

            if (options.IncludeObjectMetadata) {
                body.Append("<div class=\"officeimo-feature-meta\">Type: ")
                    .Append(OfficeHtmlText.Escape(OfficeIMO.Internal.OfficeChartTypeName.Format(chart.ChartType)))
                    .Append("</div>");
            }

            if (hasSnapshot && options.IncludeObjectMetadata) {
                body.Append("<div class=\"officeimo-feature-meta\">Series: ")
                    .Append(snapshot.SourceData.Series.Count.ToString(CultureInfo.InvariantCulture))
                    .Append("; Categories: ")
                    .Append(snapshot.SourceData.Categories.Count.ToString(CultureInfo.InvariantCulture))
                    .Append("; Cell: ")
                    .Append(snapshot.RowIndex.ToString(CultureInfo.InvariantCulture))
                    .Append(", ")
                    .Append(snapshot.ColumnIndex.ToString(CultureInfo.InvariantCulture))
                    .Append("; Size: ")
                    .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(snapshot.Width.ToPixels()))
                    .Append("x")
                    .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(snapshot.Height.ToPixels()))
                    .Append("</div>");
            }

            if (chart.GetUndrawnWords() is { Count: > 0 } words) {
                body.Append("<div class=\"officeimo-chart-text\">");
                foreach (string text in words) AppendLines(body, text);
                body.Append("</div>");
            }

            if (hasSnapshot) {
                // A rendered chart keeps its data available without competing with the picture.
                if (renderedChart) body.Append("<details class=\"officeimo-chart-details\"><summary>Chart data</summary>");
                AppendChartDataTable(body, snapshot, chart.ChartExType, chart.WaterfallTotals, options.Culture);
                if (renderedChart) body.Append("</details>");
            } else {
                diagnostics.Add(new HtmlDiagnostic(
                    "OfficeIMO.Excel.Html",
                    HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Chart data snapshot for '" + label + "' was unavailable; semantic chart data was omitted.",
                    OfficeDiagnosticSeverity.Warning,
                    "excel:chart:" + chart.DrawingOrder.ToString(CultureInfo.InvariantCulture),
                    lossKind: OfficeConversionLossKind.Omission));
                body.Append("<div class=\"officeimo-diagnostic\">Chart data snapshot unavailable; visual review may still render drawing geometry.</div>");
            }

            body.Append("</li>");
        }

        body.Append("</ul></section>");
    }

    private static bool AppendChartSvg(StringBuilder body, ExcelChart chart, string label, CultureInfo? culture, IList<HtmlDiagnostic> diagnostics) {
        string svg;
        try {
            svg = Encoding.UTF8.GetString(chart.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg, Culture = culture }).Bytes);
        } catch (Exception exception) when (exception is InvalidOperationException or OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch } or NotSupportedException or ArgumentException) {
            diagnostics.Add(new HtmlDiagnostic(
                "OfficeIMO.Excel.Html",
                HtmlConversionDiagnosticCodes.ContentOmitted,
                "Chart '" + label + "' could not be drawn; its data table is shown instead.",
                OfficeDiagnosticSeverity.Warning,
                "excel:chart:" + chart.DrawingOrder.ToString(CultureInfo.InvariantCulture),
                lossKind: OfficeConversionLossKind.Approximation));
            return false;
        }

        if (string.IsNullOrWhiteSpace(svg)) return false;
        // The output position is unique within one document and keeps the ids deterministic.
        int sequence = body.Length;
        body.Append("<figure class=\"officeimo-chart\" style=\"margin:8px 0;max-width:100%;overflow-x:auto\" role=\"img\" aria-label=\"")
            .Append(OfficeHtmlText.EscapeAttribute(label))
            .Append("\">")
            .Append(NamespaceSvgIds(AddGenericFontFallbacks(StripXmlDeclaration(svg)), "officeimo-chart-" + sequence.ToString(CultureInfo.InvariantCulture) + "-"))
            .Append("</figure>");
        return true;
    }

    /// <summary>
    /// Office faces such as Aptos are often missing on the viewing machine; without a generic
    /// family the browser falls back to a serif. Give single-family SVG text a sans-serif chain.
    /// </summary>
    private static string AddGenericFontFallbacks(string svg) =>
        System.Text.RegularExpressions.Regex.Replace(svg, "font-family=(?:\"(?<family>[^\",]+)\"|'(?<family>[^',]+)')", match => {
            string family = System.Net.WebUtility.HtmlDecode(match.Groups["family"].Value).Trim();
            return "font-family=\"" + OfficeHtmlText.EscapeAttribute(OfficeHtmlText.CssFontFamily(family)) + "\"";
        });

    private static string StripXmlDeclaration(string svg) {
        string trimmed = svg.TrimStart();
        if (!trimmed.StartsWith("<?xml", StringComparison.Ordinal)) return trimmed;
        int end = trimmed.IndexOf("?>", StringComparison.Ordinal);
        return end < 0 ? trimmed : trimmed.Substring(end + 2).TrimStart();
    }

    private static void AppendChartDataTable(StringBuilder body, ExcelChartInfo snapshot, OfficeChartType? modernType, IReadOnlyList<IReadOnlyList<int>?> totals, CultureInfo? culture) {
        ExcelChartData data = snapshot.SourceData;
        OfficeChartType defaultChartType = snapshot.ChartType;
        body.Append("<table class=\"officeimo-chart-data\"");
        if (defaultChartType == OfficeChartType.Pie || defaultChartType == OfficeChartType.Doughnut)
            OfficeHtmlChartRadialLayout.AppendAttributes(body, snapshot.RadialLayout);
        body.Append("><thead><tr><th>Series</th>");
        foreach (string category in data.Categories) {
            body.Append("<th>")
                .Append(OfficeHtmlText.Escape(category))
                .Append("</th>");
        }

        body.Append("</tr></thead><tbody>");
        int position = 0;
        // The line of a Pareto chart is calculated from its columns.
        foreach (ExcelChartSeries series in modernType == OfficeChartType.Pareto ? data.Series.Take(1) : data.Series) {
            // The Excel 2016 types are drawn as classic charts, but keep their type in the data.
            OfficeChartType chartType = modernType ?? series.ChartType ?? defaultChartType;
            body.Append("<tr");
            body.Append(" data-officeimo-chart-type=\"")
                .Append(OfficeHtmlText.EscapeAttribute(OfficeIMO.Internal.OfficeChartTypeName.Format(chartType)))
                .Append('"');
            if (position < totals.Count && totals[position] is { Count: > 0 } points)
                body.Append(" data-officeimo-chart-totals=\"").Append(string.Join(" ", points)).Append('"');
            position++;

            body.Append("><th>")
                .Append(OfficeHtmlText.Escape(series.Name))
                .Append("</th>");
            for (int i = 0; i < series.Values.Count; i++) {
                body.Append("<td");
                if (series.XValues != null && i < series.XValues.Count) {
                    body.Append(" data-officeimo-x=\"")
                        .Append(OfficeHtmlText.EscapeAttribute(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(series.XValues[i], CultureInfo.InvariantCulture)))
                        .Append('"');
                }

                OfficeHtmlChartValue.AppendContent(body, series.Values[i], culture);
                body.Append("</td>");
            }

            body.Append("</tr>");
        }

        body.Append("</tbody></table>");
    }

    private static void AppendImageInventory(StringBuilder body, IEnumerable<ExcelImage> images,
        bool includeMetadata, IList<HtmlDiagnostic> diagnostics) {
        List<ExcelImage> imageList = images.ToList();
        if (imageList.Count == 0) {
            return;
        }

        body.Append("<section class=\"officeimo-feature officeimo-images\"><h3>Images</h3><ul class=\"officeimo-feature-list\">");
        foreach (ExcelImage image in imageList) {
            string label = !string.IsNullOrWhiteSpace(image.AltTextTitle)
                ? image.AltTextTitle
                : !string.IsNullOrWhiteSpace(image.Name) ? image.Name : "Image";
            body.Append("<li class=\"officeimo-feature-item\" data-officeimo-layer-kind=\"image\" data-officeimo-layer-index=\"")
                .Append(image.DrawingOrder.ToString(CultureInfo.InvariantCulture))
                .Append("\" data-officeimo-anchor=\"")
                .Append(image.HasAbsoluteAnchor ? "absolute" : image.HasTwoCellAnchor ? "twoCell" : "oneCell")
                .Append('"');
            if (image.Hyperlink is Uri hyperlink) {
                body.Append(" data-officeimo-image-hyperlink=\"")
                    .Append(OfficeHtmlText.EscapeAttribute(hyperlink.OriginalString))
                    .Append('"');
            }
            AppendDataAttribute(body, "data-officeimo-row", image.RowIndex);
            AppendDataAttribute(body, "data-officeimo-column", image.ColumnIndex);
            AppendDataAttribute(body, "data-officeimo-width", image.Width.ToPixels());
            body.Append(" data-officeimo-width-emu=\"").Append(image.Width.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
            AppendDataAttribute(body, "data-officeimo-height", image.Height.ToPixels());
            body.Append(" data-officeimo-height-emu=\"").Append(image.Height.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
            AppendDataAttribute(body, "data-officeimo-offset-x", image.OffsetX.ToPixels());
            body.Append(" data-officeimo-offset-x-emu=\"").Append(image.OffsetX.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
            AppendDataAttribute(body, "data-officeimo-offset-y", image.OffsetY.ToPixels());
            body.Append(" data-officeimo-offset-y-emu=\"").Append(image.OffsetY.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
            AppendDataAttribute(body, "data-officeimo-rotation", image.Rotation);
            AppendDataAttribute(body, "data-officeimo-flip-horizontal", image.HorizontalFlip);
            AppendDataAttribute(body, "data-officeimo-flip-vertical", image.VerticalFlip);
            AppendDataAttribute(body, "data-officeimo-crop-left", image.Crop.Left);
            AppendDataAttribute(body, "data-officeimo-crop-top", image.Crop.Top);
            AppendDataAttribute(body, "data-officeimo-crop-right", image.Crop.Right);
            AppendDataAttribute(body, "data-officeimo-crop-bottom", image.Crop.Bottom);
            if (image.HasAbsoluteAnchor && image.TryGetAbsoluteAnchorBounds(out OfficeLength x, out OfficeLength y, out _, out _)) {
                AppendDataAttribute(body, "data-officeimo-x", x.ToPixels());
                body.Append(" data-officeimo-x-emu=\"").Append(x.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
                AppendDataAttribute(body, "data-officeimo-y", y.ToPixels());
                body.Append(" data-officeimo-y-emu=\"").Append(y.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
            }

            if (image.HasTwoCellAnchor && image.ToRowIndex.HasValue && image.ToColumnIndex.HasValue) {
                AppendDataAttribute(body, "data-officeimo-to-row", image.ToRowIndex.Value);
                AppendDataAttribute(body, "data-officeimo-to-column", image.ToColumnIndex.Value);
                AppendDataAttribute(body, "data-officeimo-to-offset-x", image.ToOffsetX.ToPixels());
                body.Append(" data-officeimo-to-offset-x-emu=\"").Append(image.ToOffsetX.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
                AppendDataAttribute(body, "data-officeimo-to-offset-y", image.ToOffsetY.ToPixels());
                body.Append(" data-officeimo-to-offset-y-emu=\"").Append(image.ToOffsetY.ToEmus().ToString(CultureInfo.InvariantCulture)).Append('"');
            }

            body.Append("><span class=\"officeimo-feature-label\">")
                .Append(OfficeHtmlText.Escape(label))
                .Append("</span>");
            if (includeMetadata) body.Append("<div class=\"officeimo-feature-meta\">Cell: ")
                .Append(image.RowIndex.ToString(CultureInfo.InvariantCulture))
                .Append(", ")
                .Append(image.ColumnIndex.ToString(CultureInfo.InvariantCulture))
                .Append("; Size: ")
                .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(image.Width.ToPixels()))
                .Append("x")
                .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(image.Height.ToPixels()))
                .Append("; Offset: ")
                .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(image.OffsetX.ToPixels()))
                .Append(", ")
                .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.FormatPositional(image.OffsetY.ToPixels()))
                .Append("; Type: ")
                .Append(OfficeHtmlText.Escape(image.ContentType))
                .Append("</div>");
            if (!string.IsNullOrWhiteSpace(image.AltText)) {
                body.Append("<p>")
                    .Append(OfficeHtmlText.Escape(image.AltText))
                    .Append("</p>");
            }

            byte[] imageBytes = image.ToBytes();
            if (imageBytes.Length == 0 || string.IsNullOrWhiteSpace(image.ContentType)) {
                diagnostics.Add(new HtmlDiagnostic(
                    "OfficeIMO.Excel.Html",
                    HtmlConversionDiagnosticCodes.ContentOmitted,
                    "Image bytes for '" + label + "' were unavailable and the image preview was omitted.",
                    OfficeDiagnosticSeverity.Warning,
                    "excel:image:" + image.DrawingOrder.ToString(CultureInfo.InvariantCulture),
                    lossKind: OfficeConversionLossKind.Omission));
            }
            if (OfficeImageReader.CreateBrowserPictureDiagnostic(imageBytes,
                    "excel:image:" + image.DrawingOrder.ToString(CultureInfo.InvariantCulture), default) is { } finding) {
                diagnostics.Add(new HtmlDiagnostic("OfficeIMO.Excel.Html", finding.Code, finding.Message, finding.Severity, finding.Location, lossKind: finding.LossKind));
            }
            AppendImagePreview(body, imageBytes, image.ContentType, label);
            body.Append("</li>");
        }

        body.Append("</ul></section>");
    }

    private static void AppendDataAttribute(StringBuilder body, string name, int value) {
        body.Append(' ')
            .Append(name)
            .Append("=\"")
            .Append(value.ToString(CultureInfo.InvariantCulture))
            .Append('"');
    }

    private static void AppendDataAttribute(StringBuilder body, string name, double value) {
        if (Math.Abs(value) < 0.0000001D) {
            return;
        }

        body.Append(' ')
            .Append(name)
            .Append("=\"")
            .Append(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture))
            .Append('"');
    }

    private static void AppendDataAttribute(StringBuilder body, string name, bool value) {
        if (!value) {
            return;
        }

        body.Append(' ')
            .Append(name)
            .Append("=\"true\"");
    }

    // Objects are not marked as image layers, so importing the page does not turn them into pictures.
    private static void AppendObjectInventory(StringBuilder body, ExcelSheet sheet, ExportedRowWindow? rowWindow) {
        bool open = false;
        long remainingBytes = ExcelImageExportOptions.DefaultMaxTotalSourceImageBytes;
        foreach (ExcelObjectPreview preview in sheet.GetObjectPreviews()) {
            if (rowWindow is { } window && !window.ContainsRow(preview.RowIndex)
                || !preview.TryReadBytes(remainingBytes, out byte[] bytes)) continue;
            remainingBytes -= bytes.LongLength;
            if (!OfficeSvgImageRenderer.TryCreateDataUri(preview.ContentType, bytes, preview.Name, null, out string source)) continue;
            if (!open) body.Append("<section class=\"officeimo-feature officeimo-objects\"><h3>Embedded objects</h3><ul class=\"officeimo-feature-list\">");
            open = true;
            body.Append("<li class=\"officeimo-feature-item\"><span class=\"officeimo-feature-label\">").Append(OfficeHtmlText.Escape(preview.Name))
                .Append("</span><img class=\"officeimo-inline-image\" alt=\"").Append(OfficeHtmlText.EscapeAttribute(preview.Name))
                .Append("\" src=\"").Append(OfficeHtmlText.EscapeAttribute(source)).Append("\"></li>");
        }
        if (open) body.Append("</ul></section>");
    }

    private static void AppendImagePreview(StringBuilder body, byte[] bytes, string contentType, string label) {
        if (bytes.Length == 0 || string.IsNullOrWhiteSpace(contentType)) {
            return;
        }

        body.Append("<img class=\"officeimo-inline-image\" alt=\"")
            .Append(OfficeHtmlText.EscapeAttribute(label))
            .Append("\" src=\"data:")
            .Append(OfficeHtmlText.EscapeAttribute(contentType))
            .Append(";base64,")
            .Append(Convert.ToBase64String(bytes))
            .Append("\">");
    }

    private static void AppendSvgResult(StringBuilder body, OfficeImageExportResult result, string idPrefix,
        bool hasHeaderFooterPictures, IList<HtmlDiagnostic> diagnostics) {
        string svg = NamespaceSvgIds(AddGenericFontFallbacks(Encoding.UTF8.GetString(result.Bytes)), idPrefix);
        body.Append("<section class=\"officeimo-sheet\" data-officeimo-source-anchor=\"")
            .Append(OfficeHtmlText.EscapeAttribute(result.Source))
            .Append("\">");
        body.Append("<h2>").Append(OfficeHtmlText.Escape(string.IsNullOrWhiteSpace(result.Name) ? "Worksheet" : result.Name)).Append("</h2>");
        body.Append("<div class=\"officeimo-visual-page\" data-officeimo-visual-owner=\"OfficeIMO.Core\">");
        body.Append(svg);
        body.Append("</div>");
        // The words of headers and footers follow the picture; pictures in them are still missing.
        foreach (IGrouping<string, OfficeDiagnostic> group in result.Diagnostics
            .Where(diagnostic => hasHeaderFooterPictures || diagnostic.Code != OfficeDiagnosticCodes.ExcelHeaderFooterUnsupported).GroupBy(CreateDiagnosticGroupKey)) {
            OfficeDiagnostic diagnostic = group.First();
            int count = group.Count();
            diagnostics.Add(ToHtmlDiagnostic(diagnostic, count));
            body.Append("<p class=\"officeimo-diagnostic\">")
                .Append(OfficeHtmlText.Escape(FormatDiagnosticMessage(diagnostic.Message, count)))
                .Append("</p>");
        }

        body.Append("</section>");
    }

    private static string CreateSvgNamespacePrefix(OfficeImageExportResult result, int index) {
        string name = !string.IsNullOrWhiteSpace(result.Name)
            ? result.Name!
            : (string.IsNullOrWhiteSpace(result.Source) ? "worksheet" : result.Source!);
        var builder = new StringBuilder("officeimo-sheet-svg-");
        foreach (char value in name) {
            if (char.IsLetterOrDigit(value)) {
                builder.Append(char.ToLowerInvariant(value));
            } else if (builder[builder.Length - 1] != '-') {
                builder.Append('-');
            }
        }

        if (builder[builder.Length - 1] != '-') {
            builder.Append('-');
        }

        builder.Append(index.ToString(CultureInfo.InvariantCulture)).Append('-');
        return builder.ToString();
    }

    private static string NamespaceSvgIds(string svg, string prefix) {
        if (string.IsNullOrEmpty(svg) || string.IsNullOrEmpty(prefix)) {
            return svg;
        }

        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (System.Text.RegularExpressions.Match match in System.Text.RegularExpressions.Regex.Matches(svg, "\\bid=(['\\\"])(?<id>[^'\\\"]+)\\1")) {
            string id = match.Groups["id"].Value;
            if (id.Length > 0 && !id.StartsWith(prefix, StringComparison.Ordinal)) {
                ids.Add(id);
            }
        }

        if (ids.Count == 0) return svg;
        const string references = "\\bid=(?<idq>['\"])(?<id>[^'\"]+)\\k<idq>|url\\(#(?<url>[^)]+)\\)|(?<hrefName>(?:xlink:)?href)=(?<hrefq>['\"])#(?<href>[^'\"]+)\\k<hrefq>";
        return System.Text.RegularExpressions.Regex.Replace(svg, references, match => {
            if (match.Groups["id"].Success) {
                string id = match.Groups["id"].Value;
                return ids.Contains(id) ? "id=" + match.Groups["idq"].Value + prefix + id + match.Groups["idq"].Value : match.Value;
            }
            if (match.Groups["url"].Success) {
                string id = match.Groups["url"].Value;
                return ids.Contains(id) ? "url(#" + prefix + id + ")" : match.Value;
            }
            string href = match.Groups["href"].Value;
            return ids.Contains(href)
                ? match.Groups["hrefName"].Value + "=" + match.Groups["hrefq"].Value + "#" + prefix + href + match.Groups["hrefq"].Value
                : match.Value;
        });
    }

    /// <summary>The profile name written to the root element; HTML importers recognize it.</summary>
    private static string GetProfileName(ExcelHtmlExportOptions options) => (options.ExportProfile == ExcelHtmlExportProfile.VisualReview
        ? OfficeHtmlConversionProfile.ExcelVisualReview
        : OfficeHtmlConversionProfile.ExcelSemanticTables).ToString();

    private static void AppendHeading(StringBuilder body, ExcelHtmlExportOptions options, string text) {
        if (options.Heading == OfficeHeadingMode.Include) body.Append("<h1>").Append(OfficeHtmlText.Escape(text)).Append("</h1>");
    }

    private static string Wrap(string body, ExcelHtmlExportOptions options, string title) {
        OfficeHtmlDocumentOptions output = options.DocumentOutput.Clone();
        output.Title = title;
        output.BodyClass = OfficeHtmlDocumentShell.MergeBodyClasses(
            "officeimo-excel-html",
            output.BodyClass);
        return OfficeHtmlDocumentShell.WrapBody(body, output, options.Style, options.Theme);
    }

    private static string GetWorkbookTitle(ExcelDocument workbook, ExcelHtmlExportOptions options, string fallback) {
        if (!string.IsNullOrWhiteSpace(options.DocumentOutput.Title)) return options.DocumentOutput.Title!;
        string? title = null;
        try {
            title = workbook.Properties?.Title;
        } catch (InvalidOperationException) {
        }

        if (!string.IsNullOrWhiteSpace(title)) return title!.Trim();
        string? path = workbook.FilePath;
        string? name = string.IsNullOrWhiteSpace(path) ? null : System.IO.Path.GetFileNameWithoutExtension(path);
        return string.IsNullOrWhiteSpace(name) ? options.DocumentOutput.TitleFallback ?? fallback : name!;
    }

    private static string GetTitle(ExcelHtmlExportOptions options, string fallback) {
        return string.IsNullOrWhiteSpace(options.DocumentOutput.Title) ? fallback : options.DocumentOutput.Title!;
    }

    private static void AppendSheetVisibilityAttribute(StringBuilder body, ExcelSheet sheet) {
        if (sheet.VeryHidden) {
            body.Append(" data-officeimo-visibility=\"veryHidden\"");
        } else if (sheet.Hidden) {
            body.Append(" data-officeimo-visibility=\"hidden\"");
        }
    }

    private static string ReadCellText(ExcelSheet sheet, int row, int column, string emptyCellText) {
        if (!sheet.TryGetCellText(row, column, out string text)) {
            return emptyCellText;
        }

        return string.IsNullOrEmpty(text) ? emptyCellText : text;
    }

    private static string ToHtmlValueKind(ExcelCellValueKind kind) =>
        kind switch {
            ExcelCellValueKind.Number => "number",
            ExcelCellValueKind.Boolean => "boolean",
            ExcelCellValueKind.Error => "error",
            ExcelCellValueKind.Formula => "formula",
            ExcelCellValueKind.DateTime => "date-time",
            ExcelCellValueKind.Other => "other",
            _ => "text"
        };

    private static string ToHtmlValueKind(ExcelNativeCellValueInfo snapshot, string cellText) =>
        ShouldUseDisplayTextRawValue(snapshot, cellText) ? "text" : ToHtmlValueKind(snapshot.Kind);

    private static string ToHtmlRawValue(ExcelNativeCellValueInfo snapshot, string cellText) =>
        snapshot.Kind == ExcelCellValueKind.DateTime && snapshot.DateTimeValue.HasValue
            ? snapshot.DateTimeValue.Value.ToString("O", CultureInfo.InvariantCulture)
            : ShouldUseDisplayTextRawValue(snapshot, cellText) ? cellText : snapshot.RawValue;

    private static bool ShouldUseDisplayTextRawValue(ExcelNativeCellValueInfo snapshot, string cellText) =>
        snapshot.Kind == ExcelCellValueKind.Text ||
        (HasSignificantWhitespace(cellText) &&
            !string.Equals(cellText, snapshot.RawValue, StringComparison.Ordinal) &&
            int.TryParse(snapshot.RawValue, NumberStyles.None, CultureInfo.InvariantCulture, out _));

    private static bool HasSignificantWhitespace(string text) =>
        text.IndexOf('\n') >= 0 ||
        text.IndexOf('\r') >= 0 ||
        text.IndexOf('\t') >= 0 ||
        text.Contains("  ");

    private static void ParseUsedRange(string usedRange, out int firstRow, out int firstColumn, out int rowCount, out int columnCount) {
        if (string.IsNullOrWhiteSpace(usedRange)) {
            firstRow = 1;
            firstColumn = 1;
            rowCount = 0;
            columnCount = 0;
            return;
        }

        string[] parts = usedRange.Split(':');
        ParseCellReference(parts[0], out firstRow, out firstColumn);
        if (parts.Length > 1) {
            ParseCellReference(parts[1], out int lastRow, out int lastColumn);
            rowCount = Math.Max(0, lastRow - firstRow + 1);
            columnCount = Math.Max(0, lastColumn - firstColumn + 1);
        } else {
            rowCount = 1;
            columnCount = 1;
        }
    }

    private static void ParseCellReference(string reference, out int row, out int column) {
        row = 0;
        column = 0;
        foreach (char ch in reference ?? string.Empty) {
            if (ch >= 'A' && ch <= 'Z') {
                column = column * 26 + (ch - 'A' + 1);
            } else if (ch >= 'a' && ch <= 'z') {
                column = column * 26 + (ch - 'a' + 1);
            } else if (ch >= '0' && ch <= '9') {
                row = row * 10 + (ch - '0');
            }
        }

        if (row <= 0) {
            row = 1;
        }

        if (column <= 0) {
            column = 1;
        }
    }

    private readonly struct ExportedRowWindow {
        private readonly int _firstRow;
        private readonly int _lastRow;

        public ExportedRowWindow(int firstRow, int exportedRows) {
            _firstRow = firstRow;
            _lastRow = exportedRows <= 0 ? firstRow - 1 : firstRow + exportedRows - 1;
        }

        public bool ContainsCellReference(string cellReference) {
            ParseCellReference(cellReference, out int row, out _);
            return ContainsRow(row);
        }

        public bool ContainsRow(int row) => row >= _firstRow && row <= _lastRow;
    }
}
