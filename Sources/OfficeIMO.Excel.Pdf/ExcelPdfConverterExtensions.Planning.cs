using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static PdfCore.PdfCreateOptions CreatePdfOptions(ExcelPdfExportOptions options, out bool preserveConfiguredFontSlots) {
            PdfCore.PdfCreateOptions pdfOptions = options.PdfOptions.Clone();
            pdfOptions.UseContentStreamCompressionByDefault();
            pdfOptions.ReportDiagnosticsTo(options.Report, "OfficeIMO.Excel.Pdf");
            pdfOptions.TableCellDiagnosticSummary = options.DiagnosticsDetail == ExcelPdfDiagnosticsDetail.Summary
                ? new WorksheetCellClippingSummary() : null;

            pdfOptions.CreateOutlineFromHeadings = true;
            preserveConfiguredFontSlots = options.HasExplicitPdfFontConfiguration;

            if (!string.IsNullOrWhiteSpace(options.PdfOptions.FontFamily) &&
                TryApplyPdfFontFamily(options.PdfOptions.FontFamily, pdfOptions, options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding)) {
                preserveConfiguredFontSlots = true;
            }

            if (options.PageSize.HasValue) {
                pdfOptions.PageSetup.Size = options.PageSize.Value;
            }

            if (options.Margins.HasValue) {
                pdfOptions.PageSetup.Margins(options.Margins.Value);
            }

            return pdfOptions;
        }

        private static void ApplyTextFallbacks(
            PdfCore.PdfCreateOptions pdfOptions,
            ExcelPdfExportOptions options,
            bool preserveConfiguredFontSlots,
            IEnumerable<PdfCore.PdfStandardFont> reservedFontSlots,
            IReadOnlyList<WorksheetPdfExportPlan> exportPlans) {
            if (!options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding ||
                options.PdfOptions.TextFallbacks == PdfCore.PdfTextFallbackFeatures.None) {
                return;
            }

            PdfCore.PdfTextFallbackFeatures fallbackFeatures = options.PdfOptions.TextFallbacks;
            if (!exportPlans.Any(plan => plan.Charts.Count > 0) &&
                (!options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) ||
                 !WorksheetHeaderFootersRequireConservativeTextFallbacks(exportPlans))) {
                fallbackFeatures = PdfCore.PdfTextDiagnostics.ResolveRequiredFallbackFeatures(
                    fallbackFeatures,
                    EnumerateWorksheetFallbackText(
                        exportPlans,
                        options.EmptyCellText,
                        options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters), options.Culture));
            }
            if (fallbackFeatures == PdfCore.PdfTextFallbackFeatures.None) {
                return;
            }

            if (preserveConfiguredFontSlots || pdfOptions.HasEmbeddedStandardFontFamily(pdfOptions.DefaultFont)) {
                fallbackFeatures &= ~PdfCore.PdfTextFallbackFeatures.DocumentFont;
            }

            pdfOptions.UseTextFallbacks(
                fallbackFeatures,
                reservedFontSlots,
                options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding,
                preserveConfiguredFontSlots,
                scriptText: EnumerateWorksheetFallbackText(
                    exportPlans,
                    options.EmptyCellText,
                    options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters), options.Culture));
        }

        private static IEnumerable<string?> EnumerateWorksheetFallbackText(
            IReadOnlyList<WorksheetPdfExportPlan> exportPlans,
            string emptyCellText,
            bool includeHeaderFooterText,
            CultureInfo? culture) {
            yield return emptyCellText;
            foreach (WorksheetPdfExportPlan plan in exportPlans) {
                yield return plan.SheetName;
                object?[,] values = plan.ExportData.Values;
                ExcelCellStyleInfo?[,]? styles = plan.ExportData.Styles;
                for (int row = 0; row < values.GetLength(0); row++) {
                    for (int column = 0; column < values.GetLength(1); column++) {
                        if (values[row, column] is string text) {
                            yield return text;
                        }

                        if (styles != null &&
                            row < styles.GetLength(0) &&
                            column < styles.GetLength(1)) {
                            yield return styles[row, column]?.NumberFormatCode;
                            // Without the Symbol or Wingdings font, the characters its codes stand for need a font.
                            // A number format can write such codes too.
                            if (styles[row, column] is { FontFamily: string family } style && PdfCore.PdfSymbolicFontEncoding.ForFamily(family) != null &&
                                PdfCore.PdfCharacterFallback.TryMapSymbolCodes(family,
                                    FormatCellValue(values[row, column], style, emptyCellText, ExcelDateSystem.NineteenHundred, culture), out string? symbols)) {
                                yield return symbols;
                            }
                        }
                    }
                }

                foreach (ExcelRichTextRun run in plan.ExportData.RichText?.Values.SelectMany(runs => runs) ?? []) {
                    if (PdfCore.PdfCharacterFallback.TryMapSymbolCodes(run.FontFamily, run.Text, out string? symbols)) yield return symbols;
                }

                foreach (var drawing in plan.DrawingObjects) yield return drawing.Text;
                if (includeHeaderFooterText && plan.HeaderFooter != null) {
                    foreach (string? text in EnumerateHeaderFooterTextZones(plan.HeaderFooter)) {
                        yield return text;
                    }
                }
            }
        }

        private static bool WorksheetHeaderFootersRequireConservativeTextFallbacks(
            IReadOnlyList<WorksheetPdfExportPlan> exportPlans) {
            foreach (WorksheetPdfExportPlan plan in exportPlans) {
                if (plan.HeaderFooter == null) {
                    continue;
                }

                foreach (string? text in EnumerateHeaderFooterTextZones(plan.HeaderFooter)) {
                    if (HeaderFooterContainsDynamicTextField(text)) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool HeaderFooterContainsDynamicTextField(string? text) {
            if (string.IsNullOrEmpty(text)) {
                return false;
            }

            for (int index = 0; index < text!.Length - 1; index++) {
                if (text[index] != '&') {
                    continue;
                }

                char token = text[index + 1];
                if (token == '&') {
                    index++;
                    continue;
                }

                if (token == '"' &&
                    TryReadHeaderFooterQuotedToken(text, index + 1, out _, out int endIndex)) {
                    index = endIndex;
                    continue;
                }

                if (token is 'D' or 'T' or 'F' or 'Z') {
                    return true;
                }
            }

            return false;
        }

        private static bool TryApplyPdfFontFamily(string? familyName, PdfCore.PdfCreateOptions pdfOptions, bool embedSystemFont, bool requireEmbeddedFont = false) {
            return pdfOptions.TryUseOfficeFontFamily(familyName, embedSystemFont, requireEmbeddedFont);
        }

        private static HashSet<PdfCore.PdfStandardFont> RegisterWorksheetFonts(PdfCore.PdfCreateOptions pdfOptions, IReadOnlyList<WorksheetPdfExportPlan> exportPlans, ExcelPdfExportOptions options, bool preserveConfiguredFontSlots, OfficeFontInfo? defaultFont) {
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots = pdfOptions.CreateRegisteredFontFamilySlots(preserveConfiguredFontSlots);

            var registeredFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            RegisterWorksheetHeaderFooterFonts(exportPlans, options, registeredFamilies, registeredFontSlots, pdfOptions);

            if (options.Uses(ExcelPdfWorksheetFeatures.CellStyles)) {
                foreach (WorksheetPdfExportPlan plan in exportPlans) {
                    ExcelCellStyleInfo?[,]? styles = plan.ExportData.Styles;
                    if (styles == null) {
                        continue;
                    }

                    int rows = Math.Min(plan.ExportedRows, styles.GetLength(0));
                    int columns = styles.GetLength(1);
                    for (int row = 0; row < rows; row++) {
                        for (int column = 0; column < columns; column++) {
                            ExcelCellStyleInfo? style = styles[row, column];
                            RegisterWorksheetFontCandidate(
                                style?.FontFamily,
                                pdfOptions,
                                registeredFamilies,
                                registeredFontSlots,
                                options,
                                plan.SheetName,
                                reportSubstitution: style?.IsFontFamilyExplicit == true || !preserveConfiguredFontSlots);
                        }
                    }
                }

                foreach (WorksheetPdfExportPlan plan in exportPlans) {
                    foreach (string? family in plan.ExportData.RichText?.Values.SelectMany(runs => runs).Select(run => run.FontFamily).Distinct() ?? []) {
                        RegisterWorksheetFontCandidate(family, pdfOptions, registeredFamilies, registeredFontSlots, options, plan.SheetName);
                    }
                }
            }

            foreach (WorksheetPdfExportPlan plan in exportPlans) {
                foreach (var drawing in plan.DrawingObjects) {
                    foreach (string? family in drawing.FontFamilies) {
                        RegisterWorksheetFontCandidate(family, pdfOptions, registeredFamilies, registeredFontSlots, options, plan.SheetName);
                    }
                }
            }

            if (options.WorksheetLayout == ExcelPdfWorksheetLayoutMode.WorksheetCanvas &&
                options.Uses(ExcelPdfWorksheetFeatures.ColumnWidths) && defaultFont.HasValue &&
                options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding && options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding) {
                RegisterWorksheetFontCandidate(defaultFont.Value.FamilyName, pdfOptions, registeredFamilies,
                    registeredFontSlots, options, exportPlans.FirstOrDefault()?.SheetName ?? string.Empty);
            }
            return registeredFontSlots;
        }

        private static void RegisterWorksheetHeaderFooterFonts(
            IReadOnlyList<WorksheetPdfExportPlan> exportPlans,
            ExcelPdfExportOptions options,
            HashSet<string> registeredFamilies,
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots,
            PdfCore.PdfCreateOptions pdfOptions) {
            if (!options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters)) {
                return;
            }

            foreach (WorksheetPdfExportPlan plan in exportPlans) {
                ExcelSheet.ExcelHeaderFooterInfo? headerFooter = plan.HeaderFooter;
                if (headerFooter == null) {
                    continue;
                }

                foreach (string? text in EnumerateHeaderFooterTextZones(headerFooter)) {
                    RegisterWorksheetHeaderFooterFontCandidate(text, pdfOptions, registeredFamilies, registeredFontSlots, options, plan.SheetName);
                }
            }
        }

        private static IEnumerable<string?> EnumerateHeaderFooterTextZones(ExcelSheet.ExcelHeaderFooterInfo headerFooter) {
            yield return headerFooter.HeaderLeft;
            yield return headerFooter.HeaderCenter;
            yield return headerFooter.HeaderRight;
            yield return headerFooter.FooterLeft;
            yield return headerFooter.FooterCenter;
            yield return headerFooter.FooterRight;
            yield return headerFooter.FirstHeaderLeft;
            yield return headerFooter.FirstHeaderCenter;
            yield return headerFooter.FirstHeaderRight;
            yield return headerFooter.FirstFooterLeft;
            yield return headerFooter.FirstFooterCenter;
            yield return headerFooter.FirstFooterRight;
            yield return headerFooter.EvenHeaderLeft;
            yield return headerFooter.EvenHeaderCenter;
            yield return headerFooter.EvenHeaderRight;
            yield return headerFooter.EvenFooterLeft;
            yield return headerFooter.EvenFooterCenter;
            yield return headerFooter.EvenFooterRight;
        }

        private static void RegisterWorksheetHeaderFooterFontCandidate(
            string? text,
            PdfCore.PdfCreateOptions pdfOptions,
            HashSet<string> registeredFamilies,
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots,
            ExcelPdfExportOptions options,
            string sheetName) {
            if (string.IsNullOrWhiteSpace(text)) {
                return;
            }

            for (int i = 0; i < text!.Length - 1; i++) {
                if (text[i] == '&' && text[i + 1] == '&') {
                    i++;
                    continue;
                }

                if (text[i] != '&' || text[i + 1] != '"') {
                    continue;
                }

                if (!TryReadHeaderFooterQuotedToken(text, i + 1, out string token, out int endIndex)) {
                    continue;
                }

                string familyName = token.Split(new[] { ',' }, 2)[0];
                // "-" stands for the body font of the workbook.
                if (familyName.Trim() != "-") RegisterWorksheetFontCandidate(familyName, pdfOptions, registeredFamilies, registeredFontSlots, options, sheetName);
                i = endIndex;
            }
        }

        private static void RegisterWorksheetFontCandidate(
            string? familyName,
            PdfCore.PdfCreateOptions pdfOptions,
            HashSet<string> registeredFamilies,
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots,
            ExcelPdfExportOptions options,
            string sheetName,
            bool reportSubstitution = true) {
            if (PdfCore.PdfCreateOptions.TryAddOfficeFontFamilyKey(familyName, registeredFamilies, normalizeKey: null, out string trimmedFamilyName)) {
                if (pdfOptions.HasRenderingProfileFamilyPlanner(trimmedFamilyName)) {
                    return;
                }

                if (pdfOptions.TryResolveFontFamilySubstitution(
                        trimmedFamilyName,
                        out PdfCore.PdfFontFamilySubstitution? substitution) &&
                    substitution != null) {
                    options.Report.Add(pdfOptions.CreateFontFamilySubstitutionWarning(
                        "OfficeIMO.Excel.Pdf",
                        "font-family-substitution",
                        sheetName,
                        trimmedFamilyName,
                        fallbackSlot: null,
                        resolvedFontFamily: substitution.TargetFontFamily,
                        additionalDetails: new Dictionary<string, string> {
                            ["sheetName"] = sheetName
                        }));
                    return;
                }

                if (pdfOptions.HasNamedFontFamily(trimmedFamilyName)) {
                    return;
                }

                bool embedSystemFont = options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding &&
                    options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding;
                if (embedSystemFont && pdfOptions.TryRegisterNamedOfficeFontFamily(trimmedFamilyName, out _)) {
                    return;
                }

                bool mapped = pdfOptions.TryRegisterMappedOfficeFontFamily(
                    trimmedFamilyName,
                    registeredFontSlots,
                    embedSystemFont,
                    out PdfCore.PdfStandardFont fallback);
                bool representedExactly =
                    mapped &&
                    (pdfOptions.EmbeddedFontFamilySlotMatches(fallback, trimmedFamilyName) ||
                     (!pdfOptions.HasEmbeddedStandardFontFamily(fallback) &&
                      PdfCore.PdfStandardFontMapper.IsStandardPdfFamilyEquivalent(trimmedFamilyName, fallback)));
                if (reportSubstitution &&
                    !representedExactly) {
                    PdfCore.PdfStandardFont reportedFallback = mapped
                        ? fallback
                        : PdfCore.PdfStandardFont.Helvetica;
                    options.Report.Add(pdfOptions.CreateFontFamilySubstitutionWarning(
                        "OfficeIMO.Excel.Pdf",
                        "font-family-substitution",
                        sheetName,
                        trimmedFamilyName,
                        reportedFallback,
                        pdfOptions.GetEmbeddedFontFamilyName(reportedFallback),
                        new Dictionary<string, string> {
                            ["sheetName"] = sheetName
                        },
                        sourceFontEmbeddingAllowed: embedSystemFont));
                }
            }
        }

        private static IReadOnlyList<WorksheetPdfExportPlan> BuildWorksheetExportPlans(ExcelDocument document, ExcelDocumentReader reader, IReadOnlyList<string> sheetNames, ExcelPdfExportOptions options, bool hasExplicitSheetSelection, PdfCore.PdfStandardFont defaultFontFamily) {
            var plans = new List<WorksheetPdfExportPlan>();
            // Every plan retains its drawing payload until the entire document is rendered.
            var imageBudget = new ExcelSourceImageBudget(ExcelImageExportOptions.DefaultMaxTotalSourceImageBytes);
            var cellBudget = new WorksheetCellBudget(options);
            var sharedStringsMayHaveRuns = new Lazy<bool>(document.SharedStringsMayHaveRuns);
            var tables = new WorkbookTableSource(document);
            if (!hasExplicitSheetSelection) {
                foreach (ExcelChartSheet chartSheet in document.ChartSheets) {
                    if (chartSheet.Hidden && options.Uses(ExcelPdfWorksheetFeatures.SheetVisibility)) continue;
                    AddWarning(options, chartSheet.Name, "worksheet-chart", $"Chart sheet '{chartSheet.Name}' is not drawn in the PDF.", OfficeConversionLossKind.Omission);
                }
            }
            for (int i = 0; i < sheetNames.Count; i++) {
                string sheetName = sheetNames[i];
                ExcelSheet? workbookSheet = GetWorkbookSheet(document, sheetName);
                if (ShouldSkipWorkbookSheet(workbookSheet, options, hasExplicitSheetSelection)) {
                    continue;
                }

                ExcelSheetReader sheet = reader.GetSheet(sheetName);
                bool rightToLeft = sheet.ReadRightToLeft(options.CancellationToken);
                bool boundedRead = IsBoundedWorksheetRead(options);
                ExcelSheet? metadataSheet = boundedRead ? null : workbookSheet;
                ExcelSheetPageSetup? pageSetup = options.Uses(ExcelPdfWorksheetFeatures.PageSetup) ? metadataSheet?.PageSetup : null;
                // Finding the used cells loads the sheet's rows, after which its settings are read without parsing every cell again.
                IReadOnlyList<string> exportRanges = GetExportRanges(sheet, workbookSheet, options);
                // A large sheet is read with buffers of its own size. The export goes on for long after that, without them.
                ExcelArrayPool.ReleaseIdle();
                ExcelSheet.ExcelHeaderFooterInfo? headerFooter = (options.Uses(ExcelPdfWorksheetFeatures.HeadersAndFooters) || options.Uses(ExcelPdfWorksheetFeatures.HeaderFooterImages)) ? metadataSheet?.GetHeaderFooter() : null;
                // Cell-anchored omissions are reported only for the cells the export covers.
                var omissionCells = new ExportedCellSet();
                bool wholeSheetExported = false;
                var materializedRanges = new List<string>(exportRanges.Count);
                var admittedRanges = new List<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)>(exportRanges.Count);
                foreach (string exportRange in exportRanges) {
                    string range = NormalizeA1Range(exportRange);
                    if (options.MaxRowsPerSheet.HasValue) range = LimitRangeRows(range, options.MaxRowsPerSheet.Value);
                    if (!ExcelA1.TryParseRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn))
                        throw new InvalidDataException("Worksheet PDF export range is invalid.");
                    materializedRanges.Add(range);
                    admittedRanges.Add((firstRow, firstColumn, lastRow, lastColumn));
                }
                AddRepeatedTitleRanges(metadataSheet, admittedRanges, options);
                cellBudget.Admit(metadataSheet, admittedRanges);
                if (StartsAtFirstCell(metadataSheet, options)) exportRanges = materializedRanges = new List<string> { cellBudget.StartAtFirstCell(materializedRanges[0]) };
                IReadOnlyDictionary<(int Row, int Column), object?>? formulaValues = CalculateFormulaValues(metadataSheet, admittedRanges);
                var drawingGeometry = metadataSheet == null ? null : new Lazy<ExcelWorksheetGeometryIndex>(() => CreateDrawingGeometry(metadataSheet, options, formulaValues));
                IReadOnlyList<WorksheetChartExportData> worksheetCharts = boundedRead
                    ? Array.Empty<WorksheetChartExportData>()
                    : ReadWorksheetCharts(workbookSheet, options, sheetName, drawingGeometry);
                for (int rangeIndex = 0; rangeIndex < exportRanges.Count; rangeIndex++) {
                    string normalizedExportRange = NormalizeA1Range(exportRanges[rangeIndex]);
                    int sourceRows = GetRangeRowCount(normalizedExportRange);
                    string materializedRange = materializedRanges[rangeIndex];
                    SheetExportData exportData = ReadSheetExportData(tables, sheet, workbookSheet, materializedRange, options, defaultFontFamily, formulaValues);
                    exportData.RichText = ReadRichTextData(metadataSheet, exportData.Values, exportData.Styles, exportData.CellReferences, sharedStringsMayHaveRuns, options);
                    IReadOnlyList<int> manualRowBreaks = options.Uses(ExcelPdfWorksheetFeatures.PageBreaks) && metadataSheet != null
                        ? metadataSheet.GetManualRowPageBreaks()
                        : Array.Empty<int>();
                    IReadOnlyList<int> manualColumnBreaks = options.Uses(ExcelPdfWorksheetFeatures.PageBreaks) && metadataSheet != null
                        ? metadataSheet.GetManualColumnPageBreaks()
                        : Array.Empty<int>();
                    object?[,] values = exportData.Values;
                    int rows = values.GetLength(0);
                    int columns = values.GetLength(1);
                    bool hasTable = rows > 0 && columns > 0 && HasWorksheetTableContent(exportData);
                    int exportedRows = options.MaxRowsPerSheet.HasValue
                        ? Math.Min(rows, options.MaxRowsPerSheet.Value)
                        : rows;
                    if (options.MaxRowsPerSheet.HasValue && sourceRows > exportedRows) {
                        AddWarning(
                            options,
                            sheetName,
                            "worksheet-rows",
                            $"Worksheet export was truncated from {sourceRows.ToString(CultureInfo.InvariantCulture)} to {exportedRows.ToString(CultureInfo.InvariantCulture)} rows because MaxRowsPerSheet is set.");
                    }
                    if (boundedRead) {
                        AddWarning(
                            options,
                            sheetName,
                            "worksheet-bounded-read",
                            "The bounded worksheet path preserved values, direct cell styles, and built-in Excel table styles without materializing the full worksheet. Print settings, repeated titles, merges, hyperlinks, conditional formatting, row and column sizing, and worksheet media were not inspected.");
                    }

                    bool limitedToRange = !boundedRead && HasWorksheetPrintArea(workbookSheet, options) || options.MaxRowsPerSheet.HasValue;
                    bool hasHiddenCells = !limitedToRange && options.Uses(ExcelPdfWorksheetFeatures.HiddenRowsAndColumns) && HasHiddenRowsOrColumns(workbookSheet, options.CancellationToken);
                    ExportedCellSet? exportedCells = null;
                    if ((limitedToRange || hasHiddenCells) && exportData.CellReferences != null) {
                        omissionCells.Add(exportData.CellReferences, exportedRows);
                        if (limitedToRange) (exportedCells = new ExportedCellSet()).Add(exportData.CellReferences, exportedRows);
                    } else wholeSheetExported = true;
                    var geometry = CreateWorksheetGeometry(metadataSheet, normalizedExportRange, options);
                    if (drawingGeometry != null && FitsRowsToText(options)) geometry.AutomaticRowHeight = row => drawingGeometry.Value.AutomaticRowHeight?.Invoke(row) ?? 0D;
                    // A drawing in hidden rows or columns alone is left out; one that reaches visible cells is drawn over those.
                    // Drawings beside the used cells stay, which only a print area or a row limit leaves out.
                    var filter = new WorksheetDrawingFilter(metadataSheet != null && options.Uses(ExcelPdfWorksheetFeatures.HiddenRowsAndColumns)
                            && HasHiddenRowsOrColumns(metadataSheet, options.CancellationToken) ? drawingGeometry!.Value : null,
                        metadataSheet?.DefaultRowsHidden == true, exportedCells);
                    IReadOnlyList<WorksheetImageExportData> images = boundedRead
                        ? Array.Empty<WorksheetImageExportData>()
                        : ReadWorksheetImages(workbookSheet, options, sheetName, filter, imageBudget, geometry, drawingGeometry!);
                    IReadOnlyList<WorksheetChartExportData> charts = boundedRead
                        ? Array.Empty<WorksheetChartExportData>()
                        : PlaceWorksheetCharts(worksheetCharts, filter, geometry);
                    var drawings = ReadWorksheetDrawingObjects(metadataSheet, options, sheetName, filter, imageBudget, geometry, drawingGeometry);
                    ReportOmitted(options, sheetName, "worksheet-drawing-object", filter.HiddenDrawings,
                        " picture(s), chart(s) or shape(s) lie in hidden rows or columns and are not drawn in the PDF.");
                    if (!hasTable && images.Count == 0 && charts.Count == 0 && drawings.Count == 0) {
                        continue;
                    }

                    bool hasPrintArea = !boundedRead && HasWorksheetPrintArea(workbookSheet, options);
                    plans.Add(new WorksheetPdfExportPlan(
                        sheetName,
                        pageSetup,
                        headerFooter,
                        exportData,
                        images,
                        charts,
                        hasTable,
                        exportedRows,
                        manualRowBreaks,
                        manualColumnBreaks,
                        CreateSheetBookmarkName(sheetName, plans.Count + 1),
                        geometry,
                        hasPrintArea || options.MaxRowsPerSheet.HasValue) {
                            PrintOptions = options.Uses(ExcelPdfWorksheetFeatures.PageSetup) ? metadataSheet?.ReadPrintOptions() : null,
                            RightToLeft = rightToLeft,
                            Sheet = metadataSheet,
                            FormulaValues = formulaValues,
                            DrawingFilter = filter,
                            LeavesOutBlankPages = workbookSheet?.Document.SourceLayout is { KeepsBlankPages: false },
                            DrawingObjects = drawings
                        });
                }
                if (!boundedRead) ReportWorksheetContentOmissions(workbookSheet, options, sheetName, wholeSheetExported ? null : omissionCells);
                ExcelArrayPool.ReleaseIdle();
            }

            return plans;
        }

        private static IReadOnlyList<WorksheetChartExportData> PlaceWorksheetCharts(IReadOnlyList<WorksheetChartExportData> charts, WorksheetDrawingFilter filter,
            WorksheetGeometryData geometry) {
            var placed = new List<WorksheetChartExportData>(charts.Count);
            foreach (WorksheetChartExportData chart in charts) {
                ExcelChartInfo snapshot = chart.Snapshot;
                if (filter.HiddenCells != null && chart.Source?.TryPlaceInVisibleCells(filter.HiddenCells, filter.DefaultRowsHidden, ref snapshot) == false) {
                    filter.HiddenDrawings++;
                    continue;
                }
                if (snapshot.Absolute is { } place) {
                    // The cell the PDF shows there, as for pictures and shapes.
                    var cell = geometry.AbsoluteOrigin(PixelsToPoints(place.X), PixelsToPoints(place.Y));
                    snapshot = snapshot.AtCell(cell.Row, cell.Column);
                }
                if (!filter.Exports(snapshot.RowIndex, snapshot.ColumnIndex)) continue;
                placed.Add(ReferenceEquals(snapshot, chart.Snapshot) ? chart : new WorksheetChartExportData(snapshot) { Source = chart.Source, Order = chart.Order, GroupMember = chart.GroupMember });
            }
            return placed;
        }

        private static bool HasWorksheetTableContent(SheetExportData exportData) {
            if (exportData.ConditionalFills?.Icons.Count > 0 || exportData.ConditionalFills?.DataBars.Count > 0 ||
                exportData.ConditionalFills?.FillColors.Count > 0) return true;
            object?[,] values = exportData.Values;
            for (int row = 0; row < values.GetLength(0); row++) {
                for (int column = 0; column < values.GetLength(1); column++) {
                    object? value = values[row, column];
                    if (value is string text ? text.Length > 0 : value != null) {
                        return true;
                    }
                }
            }

            ExcelCellStyleInfo?[,]? styles = exportData.Styles;
            if (styles != null) {
                for (int row = 0; row < styles.GetLength(0); row++) {
                    for (int column = 0; column < styles.GetLength(1); column++) {
                        if (styles[row, column] is ExcelCellStyleInfo style && HasVisibleBlankCellStyle(style)) {
                            return true;
                        }
                    }
                }
            }

            SheetCellReferences? cellReferences = exportData.CellReferences;
            if (cellReferences == null || exportData.StructuredTables.Count == 0) {
                return false;
            }

            for (int row = 0; row < cellReferences.RowCount; row++) {
                for (int column = 0; column < cellReferences.ColumnCount; column++) {
                    if (GetStructuredTableCellVisual(exportData.StructuredTables, cellReferences, row, column) != null) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool HasVisibleBlankCellStyle(ExcelCellStyleInfo style) =>
            style.FillColorArgb != null ||
            style.FillPatternType != null ||
            style.FillPatternForegroundColorArgb != null ||
            style.FillPatternBackgroundColorArgb != null ||
            style.FillGradientUnsupported ||
            style.FillGradientStartColorArgb != null ||
            style.FillGradientEndColorArgb != null ||
            style.FillGradientStops.Count > 0 ||
            style.FillGradientDegree.HasValue ||
            style.Border != null;

        private static int GetRangeRowCount(string normalizedRange) {
            return ExcelA1.TryParseRange(normalizedRange, out int firstRow, out _, out int lastRow, out _)
                ? Math.Max(0, lastRow - firstRow + 1)
                : 0;
        }

        private static string LimitRangeRows(string normalizedRange, int maximumRows) {
            if (maximumRows <= 0 ||
                !ExcelA1.TryParseRange(normalizedRange, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return normalizedRange;
            }

            int limitedLastRow = Math.Min(lastRow, firstRow + maximumRows - 1);
            return ToA1Range(firstRow, firstColumn, limitedLastRow, lastColumn);
        }

        private static WorksheetGeometryData CreateWorksheetGeometry(ExcelSheet? workbookSheet, string normalizedRange, ExcelPdfExportOptions options) {
            ExcelA1.TryParseRange(normalizedRange, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn);
            var geometry = new WorksheetGeometryData(
                Math.Max(1, firstRow),
                Math.Max(1, firstColumn),
                Math.Max(Math.Max(1, firstRow), lastRow),
                Math.Max(Math.Max(1, firstColumn), lastColumn),
                workbookSheet?.DefaultColumnWidth?.ToCharacters(workbookSheet) is double defaultColumnWidth && defaultColumnWidth > 0D ? defaultColumnWidth : (double?)null,
                workbookSheet?.BaseColumnWidth ?? 8D,
                workbookSheet?.DefaultRowHeight?.ToPoints() is double defaultRowHeight && defaultRowHeight > 0D ? defaultRowHeight : ExcelDefaultCellSizes.EmptyRowPoints,
                workbookSheet?.GetColumnDefinitions(options.CancellationToken) ?? Array.Empty<ExcelColumnInfo>(),
                workbookSheet?.GetRowDefinitions() ?? Array.Empty<ExcelRowInfo>(),
                options.Uses(ExcelPdfWorksheetFeatures.ColumnWidths),
                options.Uses(ExcelPdfWorksheetFeatures.RowHeights),
                options.Uses(ExcelPdfWorksheetFeatures.HiddenRowsAndColumns), workbookSheet?.DefaultRowsHidden == true);
            if (workbookSheet != null) geometry.WorkbookDigitWidthPixels = new Lazy<double>(() => ExcelPartRef.GetMaximumDigitWidth(ExcelPartRef.WorksheetForMetadata(workbookSheet)));
            if (workbookSheet?.Document.SourceLayout is { } layout) geometry.MaximumDigitWidthPoints = layout.ColumnDigitWidth * 72D / 96D;
            return geometry;
        }

        private static IReadOnlyDictionary<string, string> BuildSheetDestinationMap(IReadOnlyList<WorksheetPdfExportPlan> exportPlans) {
            var destinations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (WorksheetPdfExportPlan plan in exportPlans) {
                if (!destinations.ContainsKey(plan.SheetName)) destinations.Add(plan.SheetName, plan.BookmarkName);
            }

            return destinations;
        }

        private static IReadOnlyDictionary<string, string> BuildCellDestinationMap(IReadOnlyList<WorksheetPdfExportPlan> exportPlans) {
            var targetCells = CollectInternalHyperlinkTargetCells(exportPlans);
            if (targetCells.Count == 0) {
                return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            }

            var destinations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (WorksheetPdfExportPlan plan in exportPlans) {
                SheetCellReferences? references = plan.ExportData.CellReferences;
                if (references == null) {
                    continue;
                }

                int rows = Math.Min(plan.ExportedRows, references.RowCount);
                int columns = references.ColumnCount;
                for (int row = 0; row < rows; row++) {
                    for (int column = 0; column < columns; column++) {
                        string cellReference = references[row, column];
                        string key = CreateCellDestinationKey(plan.SheetName, cellReference);
                        if (targetCells.Contains(key) && !destinations.ContainsKey(key)) {
                            destinations[key] = CreateCellBookmarkName(plan.BookmarkName, cellReference);
                        }
                    }
                }
            }

            return destinations;
        }

        private static HashSet<string> CollectInternalHyperlinkTargetCells(IReadOnlyList<WorksheetPdfExportPlan> exportPlans) {
            var targetCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (WorksheetPdfExportPlan plan in exportPlans) {
                ExcelHyperlinkInfo?[,]? hyperlinks = plan.ExportData.Hyperlinks;
                if (hyperlinks == null) {
                    continue;
                }

                int rows = Math.Min(plan.ExportedRows, hyperlinks.GetLength(0));
                int columns = hyperlinks.GetLength(1);
                for (int row = 0; row < rows; row++) {
                    for (int column = 0; column < columns; column++) {
                        ExcelHyperlinkInfo? hyperlink = hyperlinks[row, column];
                        if (hyperlink == null || hyperlink.IsExternal) {
                            continue;
                        }

                        if (TryParseInternalTarget(hyperlink.Target, plan.SheetName, out string? sheetName, out string? cellReference)) {
                            targetCells.Add(CreateCellDestinationKey(sheetName!, cellReference!));
                        }
                    }
                }
            }

            return targetCells;
        }

        private static string CreateSheetBookmarkName(string sheetName, int index) {
            var builder = new System.Text.StringBuilder();
            foreach (char value in sheetName) {
                if (char.IsLetterOrDigit(value)) {
                    builder.Append(char.ToLowerInvariant(value));
                } else if (builder.Length > 0 && builder[builder.Length - 1] != '-') {
                    builder.Append('-');
                }
            }

            string token = builder.ToString().Trim('-');
            if (token.Length > 40) {
                token = token.Substring(0, 40).Trim('-');
            }

            return token.Length == 0
                ? "excel-sheet-" + index.ToString(CultureInfo.InvariantCulture)
                : "excel-sheet-" + index.ToString(CultureInfo.InvariantCulture) + "-" + token;
        }

        private static string CreateCellBookmarkName(string sheetBookmarkName, string cellReference) {
            return sheetBookmarkName + "-" + cellReference.Replace("$", string.Empty).ToLowerInvariant();
        }

        private static string CreateCellDestinationKey(string sheetName, string cellReference) {
            return sheetName.Trim() + "!" + cellReference.Replace("$", string.Empty).ToUpperInvariant();
        }

    }
}
