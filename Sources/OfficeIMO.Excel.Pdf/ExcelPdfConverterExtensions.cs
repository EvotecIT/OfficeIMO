using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    /// <summary>
    /// First-party Excel workbook to PDF conversion helpers.
    /// </summary>
    public static partial class ExcelPdfConverterExtensions {


        private static PdfCore.PdfDocument ConvertToPdfDocument(ExcelDocument document, ExcelPdfExportOptions options) {
            ArgumentNullException.ThrowIfNull(document);

            IReadOnlyList<string> sheetNames = GetSheetNames(document, options);
            ExcelDocument? pivotCopy = CreatePivotRenderedCopy(document, options);
            if (pivotCopy == null) return ConvertToPdfDocument(document, options, document.HeaderFooterFilePath, sheetNames);
            PdfCore.PdfDocument? pdf = null;
            try {
                pdf = ConvertToPdfDocument(pivotCopy, options, document.HeaderFooterFilePath, sheetNames);
                // Pages composed while the PDF is written still read the copy, which then lives as long as the model.
                if (options.SavesModelOnce) pdf.RetainConversionInput(pivotCopy);
                return pdf;
            } finally {
                if (pdf?.ConversionInput == null) pivotCopy.Dispose();
            }
        }

        private static PdfCore.PdfDocument ConvertToPdfDocument(ExcelDocument document, ExcelPdfExportOptions options, string? workbookPath,
            IReadOnlyList<string> sheetNames) {
            CancellationToken cancellationToken = options.CancellationToken;
            cancellationToken.ThrowIfCancellationRequested();
            PdfCore.PdfCreateOptions pdfOptions = CreatePdfOptions(options, out bool preserveConfiguredFontSlots);
            PdfCore.PdfStandardFont defaultFontFamily = PdfCore.PdfStandardFontMapper.GetFontFamily(pdfOptions.DefaultFont);
            // Styled output needs the original serial, including negative sub-day durations
            // and precision that a DateTime carrier cannot preserve.
            using ExcelDocumentReader reader = document.CreateReader(new ExcelReaderOptions {
                TreatDatesUsingNumberFormat = !options.Uses(ExcelPdfWorksheetFeatures.CellStyles),
                MaxRangeCells = options.MaxWorksheetPositions
            });
            bool hasExplicitSheetSelection = HasExplicitSheetSelection(options);
            IReadOnlyList<WorksheetPdfExportPlan> exportPlans = BuildWorksheetExportPlans(document, reader, sheetNames, options, hasExplicitSheetSelection, defaultFontFamily);
            cancellationToken.ThrowIfCancellationRequested();
            ReportAccountingUnderlineApproximations(exportPlans, options);
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots = RegisterWorksheetFonts(pdfOptions, exportPlans, options, preserveConfiguredFontSlots, document.GetWorkbookDefaultFontInfo());
            ApplyTextFallbacks(pdfOptions, options, preserveConfiguredFontSlots, registeredFontSlots, exportPlans);
            // Standard slots still without a font file take the theme fallback font, embedded, before column widths are measured.
            if (options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding) pdfOptions.ApplyDefaultFontEmbedding(standardMetrics: true);
            else pdfOptions.EmbedDefaultFonts = false;
            ApplyWorksheetColumnFontMetrics(document, pdfOptions, options, exportPlans);
            ApplyWorksheetTextLayout(document, pdfOptions, options, exportPlans);
            PlaceDrawingsOverFittedRows(exportPlans, options);
            StretchDrawings(exportPlans);
            MeasureObjectPictures(exportPlans);
            // Excel prints header and footer text in the workbook body font unless the text formats it.
            // It keeps the size of that font where the font itself is missing.
            if (document.GetWorkbookDefaultFontInfo() is OfficeFontInfo bodyFont) {
                options.WorkbookFontFamily = bodyFont.FamilyName;
                options.RunningLineFontSize = bodyFont.Size > 0D ? bodyFont.Size : null;
                if (!string.IsNullOrWhiteSpace(bodyFont.FamilyName) &&
                    pdfOptions.TryResolveNamedFontFace(bodyFont.FamilyName, false, false, out _, allowSubstitution: false))
                    options.RunningLineFontFamily = bodyFont.FamilyName;
            }
            var pdf = PdfCore.PdfDocument.CreateForImportedLayout(pdfOptions);
            IReadOnlyDictionary<string, string> sheetDestinations = BuildSheetDestinationMap(exportPlans);
            IReadOnlyDictionary<string, string> cellDestinations = BuildCellDestinationMap(exportPlans);
            var positionedGroups = PreparePositionedWorksheetGroups(exportPlans, options);
            foreach (var worksheet in exportPlans.GroupBy(plan => plan.SheetName, StringComparer.OrdinalIgnoreCase)) {
                cancellationToken.ThrowIfCancellationRequested();
                WorksheetPdfExportPlan[] worksheetPlans = worksheet.ToArray();
                WorksheetPdfExportPlan firstPlan = worksheetPlans[0];
                if (positionedGroups != null && positionedGroups.TryGetValue(firstPlan.SheetName, out var group)) {
                    if (firstPlan == group[0].Plan) {
                        AddPositionedWorksheetPage(pdf, document.DateSystem, group, options,
                            sheetDestinations, cellDestinations, defaultFontFamily);
                    }
                    continue;
                }
                if (options.WorksheetLayout == ExcelPdfWorksheetLayoutMode.WorksheetCanvas) {
                    AddWorksheetCanvasPages(pdf, document, worksheetPlans, options, sheetDestinations, cellDestinations, defaultFontFamily, workbookPath);
                    continue;
                }

                pdf.Page(page => {
                    ApplyWorksheetPageSetup(page, firstPlan.PageSetup, options);
                    ApplyWorksheetHeaderFooter(page, firstPlan.HeaderFooter, firstPlan.SheetName, workbookPath, options, firstPlan.PageSetup);
                    page.Content(content => content.Item(item => {
                        var repeatedTitles = new RepeatedTitleAllowance(options);
                        for (int areaIndex = 0; areaIndex < worksheetPlans.Length; areaIndex++) {
                            WorksheetPdfExportPlan plan = worksheetPlans[areaIndex];
                            object?[,] values = plan.ExportData.Values;
                            int columns = values.GetLength(1);
                            if (areaIndex > 0) item.PageBreak();
                            item.Bookmark(plan.BookmarkName);
                            if (options.IncludeSheetHeadings && areaIndex == 0) {
                                item.H1(plan.SheetName);
                            }

                            IReadOnlyDictionary<string, IReadOnlyList<WorksheetImageExportData>> imagesByCellReference = CreateWorksheetImageMap(plan);
                            foreach (WorksheetImageExportData image in plan.Images) {
                                cancellationToken.ThrowIfCancellationRequested();
                                if (!imagesByCellReference.ContainsKey(NormalizeCellReference(image.CellReference))) {
                                    item.Image(image.Bytes, global::OfficeIMO.OfficeLength.Points(image.WidthPoints), global::OfficeIMO.OfficeLength.Points(image.HeightPoints), CreateWorksheetFlowImageStyle(image), linkUri: image.LinkUri, linkContents: image.LinkUri != null ? image.AlternativeText : null);
                                }
                            }

                            foreach (WorksheetChartExportData chart in plan.Charts) {
                                cancellationToken.ThrowIfCancellationRequested();
                                AddWorksheetChart(item, chart, plan.SheetName, options);
                            }

                            if (plan.HasTable) {
                                IReadOnlyList<TableChunk> chunks = CreateTableChunks(plan, options, columns,
                                    maximumProjectedCells: repeatedTitles.GetMaxProjectedCells(plan, columns));
                                repeatedTitles.Use(plan, columns, chunks.Sum(static chunk => (long)chunk.RowIndexes.Count * chunk.ColumnIndexes.Count));
                                for (int chunkIndex = 0; chunkIndex < chunks.Count; chunkIndex++) {
                                    cancellationToken.ThrowIfCancellationRequested();
                                    TableChunk chunk = chunks[chunkIndex];
                                    SheetExportData data = SelectPageCells(plan, chunk, options);
                                    int[] pageRows = Enumerable.Range(0, chunk.RowIndexes.Count).ToArray();
                                    PdfCore.PdfTableStyle tableStyle = CreateTableStyle(options, plan.PageSetup, pageRows, chunk.HeaderRowCount, data.Styles, data.ConditionalFills, data.CellReferences, data.StructuredTables, data.ColumnWidths, data.RowHeights, 0, chunk.ColumnIndexes.Count);
                                    ApplyGeneralCellAlignments(tableStyle, data.Values, pageRows);
                                    tableStyle.DiagnosticCellAddress = CreateWorksheetCellAddress(plan.SheetName, data.CellReferences, data.MergedCells);
                                    double originalFontSize = CreateBaseTableStyle(options).FontSize?.ToPoints() ?? GetDefaultTableFontSize(options);
                                    double cellFontScale = (tableStyle.FontSize?.ToPoints() ?? originalFontSize) / originalFontSize;
                                    if (chunkIndex > 0) {
                                        item.PageBreak();
                                    }

                                    item.Table(
                                        CreatePdfRows(data.Values, data.Styles, data.Hyperlinks, data.CellReferences, data.StructuredTables, data.MergedCells, imagesByCellReference, pageRows, 0, chunk.ColumnIndexes.Count, options.EmptyCellText, sheetDestinations, cellDestinations, plan.SheetName, defaultFontFamily, fontScale: cellFontScale, dateSystem: document.DateSystem, culture: options.Culture, richText: data.RichText),
                                        new PdfCore.PdfTableOptions { Style = tableStyle });
                                }
                            }
                        }
                    }));
                });
            }

            if (exportPlans.Count == 0) {
                // A spreadsheet application prints nothing for an empty workbook. A PDF needs
                // one page, so emit a blank page and say why instead of inventing content.
                pdf.PageBreak(preserveEmptyPage: true);
                AddWarning(options, string.Empty, "workbook-empty",
                    "The workbook has no printable worksheet content, so the PDF contains one blank page.",
                    OfficeConversionLossKind.None);
            }

            cancellationToken.ThrowIfCancellationRequested();
            return pdf;
        }

        /// <summary>
        /// Converts an Excel workbook to a PDF document and returns conversion diagnostics with it.
        /// </summary>
        internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this ExcelDocument document, ExcelPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(document);
            return ConvertEffective(document, ExcelPdfExportOptions.CreateEffective(options), cancellationToken);
        }

        /// <summary>Converts with options already copied and validated by <see cref="ExcelPdfExportOptions.CreateEffective"/>.</summary>
        private static PdfCore.PdfDocumentConversionResult ConvertEffective(ExcelDocument document, ExcelPdfExportOptions operation, CancellationToken cancellationToken) =>
            OfficeInvalidFile.Convert(OfficeLimitOwners.Excel, () => ConvertEffectiveCore(document, operation, cancellationToken));

        private static PdfCore.PdfDocumentConversionResult ConvertEffectiveCore(ExcelDocument document, ExcelPdfExportOptions operation, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(document);
            operation.CancellationToken = cancellationToken;
            PdfCore.PdfDocument pdf = ConvertToPdfDocument(document, operation);
            return new PdfCore.PdfDocumentConversionResult(pdf, operation.Report);
        }

        private static PdfCore.PdfImageStyle CreateConverterImageStyle() => new() {
            ScaleDownToFit = true
        };

        private static PdfCore.PdfImageStyle CreateConverterImageStyle(WorksheetImageExportData image) {
            PdfCore.PdfImageStyle style = CreateConverterImageStyle();
            style.Rotation = -image.RotationDegrees;
            style.HorizontalFlip = image.HorizontalFlip;
            style.VerticalFlip = image.VerticalFlip;
            style.Crop = image.SourceCrop ?? global::OfficeIMO.OfficeImageSourceCrop.None;
            style.AltText = image.AlternativeText;
            return style;
        }

        private static PdfCore.PdfImageStyle CreateWorksheetFlowImageStyle(WorksheetImageExportData image) {
            PdfCore.PdfImageStyle style = CreateConverterImageStyle(image);
            style.Alignment = global::OfficeIMO.OfficeAlignment.Left;
            style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(4);
            style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(6);
            return style;
        }





















    }
}
