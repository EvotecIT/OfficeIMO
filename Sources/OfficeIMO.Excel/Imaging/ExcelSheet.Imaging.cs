using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Creates a format-neutral visual snapshot for the worksheet area that <see cref="ExcelImageExportOptions.Scope"/> selects.
        /// </summary>
        public ExcelRangeVisualInfo CreateVisualSnapshot(ExcelImageExportOptions? options = null) {
            ExcelImageExportOptions resolved = NormalizeWorksheetImageOptions(options);
            WorksheetImageRangeResolution range = ResolveWorksheetImageRanges(resolved, allowMultipleResults: false)[0];
            return ExcelRangeVisualSnapshotBuilder.Build(this, range.Range, resolved, range.Diagnostics);
        }

        /// <summary>Renders one image of the worksheet from options the caller's entry point already resolved.</summary>
        private OfficeImageExportResult RenderImage(
            OfficeImageExportFormat format,
            ExcelImageExportOptions resolved,
            CancellationToken cancellationToken) {
            return OfficeImageExportExecutionScope.Run(
                resolved,
                cancellationToken,
                token => {
                    WorksheetImageRangeResolution range = ResolveWorksheetImageRanges(
                        resolved,
                        allowMultipleResults: false)[0];
                    token.ThrowIfCancellationRequested();
                    ExcelRangeVisualInfo snapshot = ExcelRangeVisualSnapshotBuilder.Build(
                        this,
                        range.Range,
                        resolved,
                        range.Diagnostics,
                        cancellationToken: token);
                    return ExcelRangeImageRenderer.Render(snapshot, format, resolved, token);
                });
        }

        /// <summary>Streams the worksheet's images to a consumer without retaining earlier payloads.</summary>
        private void ExportImages(
            OfficeImageExportFormat format,
            OfficeImageExportConsumer consumer,
            ExcelImageExportOptions resolved,
            CancellationToken cancellationToken) {
            IReadOnlyList<ExcelWorksheetImagePage>? pages = null;
            OfficeImageExportBatchProcessor.RunWithPreflight(
                resolved,
                operationCancellationToken => {
                    pages = PlanImagePages(resolved, applyPageSelector: true, operationCancellationToken);
                    return pages.Count;
                },
                (accept, operationCancellationToken) => RenderImagePages(
                    format, pages!, resolved, accept, operationCancellationToken),
                consumer,
                cancellationToken);
        }

        /// <summary>
        /// Renders planned pages, from one or several worksheets, with up to <see cref="OfficeImageExportOptions.MaxDegreeOfParallelism"/>
        /// pages at a time, and passes the results on in page order.
        /// </summary>
        internal static void RenderImagePages(
            OfficeImageExportFormat format,
            IReadOnlyList<ExcelWorksheetImagePage> pages,
            ExcelImageExportOptions options,
            OfficeImageExportConsumer accept,
            CancellationToken cancellationToken) {
            var encodingBudget = new OfficeImageExportEncodingBudget(options.MaxOutputBytes);
            OfficeImageExportBatchProcessor.ForEachOrdered(
                pages,
                options.MaxDegreeOfParallelism,
                (page, _, token) => page.Sheet.RenderImagePage(format, page, token, encodingBudget),
                accept,
                cancellationToken);
        }

        /// <summary>
        /// Resolves the images one worksheet export produces: print-area areas and page-break pages, narrowed by the page selector
        /// when <paramref name="applyPageSelector"/> is set. Reads the header and footer once for every page.
        /// </summary>
        internal IReadOnlyList<ExcelWorksheetImagePage> PlanImagePages(
            ExcelImageExportOptions options,
            bool applyPageSelector,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<WorksheetImageRangeResolution> ranges = ResolveWorksheetImageRanges(
                options,
                allowMultipleResults: true,
                cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<int> selected = applyPageSelector && options.PageSelector != null
                ? options.PageSelector.ResolveOutputs(ranges.Count, options.MaxOutputs)
                : Enumerable.Range(1, ranges.Count).ToArray();
            ExcelHeaderFooterInfo? headerFooter = options.PageBreaks == ExcelImageExportPageBreaks.Manual
                ? GetHeaderFooter(options.MaxTotalSourceImageBytes)
                : null;
            cancellationToken.ThrowIfCancellationRequested();
            var pages = new List<ExcelWorksheetImagePage>(selected.Count);
            foreach (int pageNumber in selected) {
                pages.Add(new ExcelWorksheetImagePage(this, ranges[pageNumber - 1], options, headerFooter, pageNumber, ranges.Count));
            }
            return pages.AsReadOnly();
        }

        private OfficeImageExportResult RenderImagePage(
            OfficeImageExportFormat format,
            ExcelWorksheetImagePage page,
            CancellationToken cancellationToken,
            OfficeImageExportEncodingBudget encodingBudget) {
            cancellationToken.ThrowIfCancellationRequested();
            var sourceImageBudget = new ExcelSourceImageBudget(page.Options.MaxTotalSourceImageBytes);
            sourceImageBudget.Consume(page.HeaderFooter?.SourceImageByteCount ?? 0L);
            return RenderWorksheetImageResult(
                format,
                page.Range,
                page.Options,
                page.HeaderFooter,
                sourceImageBudget,
                page.PageNumber,
                page.PageCount,
                cancellationToken,
                encodingBudget);
        }

        private static ExcelImageExportOptions NormalizeWorksheetOptions(ExcelImageExportOptions? options) {
            ExcelImageExportOptions resolved = (options ?? new ExcelImageExportOptions()).CreateEffectiveImageExportOptions<ExcelImageExportOptions>();
            resolved.ConditionalFormattingDate ??= DateTime.Today;
            resolved.HeaderFooterDateTime ??= DateTime.Now;
            return resolved;
        }

        private static ExcelImageExportOptions NormalizeWorksheetImageOptions(ExcelImageExportOptions? options) {
            ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
            resolved.RejectPageSelector("A single-image worksheet export");
            return resolved;
        }

        /// <summary>One image of a worksheet export: the worksheet, its resolved area and the page it is in the worksheet.</summary>
        internal sealed class ExcelWorksheetImagePage {
            internal ExcelWorksheetImagePage(
                ExcelSheet sheet,
                WorksheetImageRangeResolution range,
                ExcelImageExportOptions options,
                ExcelHeaderFooterInfo? headerFooter,
                int pageNumber,
                int pageCount) {
                Sheet = sheet;
                Range = range;
                Options = options;
                HeaderFooter = headerFooter;
                PageNumber = pageNumber;
                PageCount = pageCount;
            }

            internal ExcelSheet Sheet { get; }
            internal WorksheetImageRangeResolution Range { get; }
            internal ExcelImageExportOptions Options { get; }
            internal ExcelHeaderFooterInfo? HeaderFooter { get; }
            internal int PageNumber { get; }
            internal int PageCount { get; }
        }

        private IReadOnlyList<WorksheetImageRangeResolution> ResolveWorksheetImageRanges(
            ExcelImageExportOptions options,
            bool allowMultipleResults,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (options.Scope == ExcelImageExportScope.Range) {
                if (TryNormalizeWorksheetImageRange(options.Range!, out string? normalizedRange)) {
                    return ApplyManualPageBreakSplits(
                        SingleImageRange(normalizedRange!, Array.Empty<OfficeDiagnostic>()),
                        options,
                        allowMultipleResults,
                        cancellationToken);
                }

                throw new ArgumentException("Worksheet image export range must be a supported A1 cell or range reference.", nameof(options));
            }

            var diagnostics = new List<OfficeDiagnostic>();
            if ((options.Scope == ExcelImageExportScope.PrintArea)) {
                string? printArea = GetPrintAreaText();
                cancellationToken.ThrowIfCancellationRequested();
                string source = Name + "!_xlnm.Print_Area";
                if (string.IsNullOrWhiteSpace(printArea)) {
                    diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                        OfficeDiagnosticSeverity.Information,
                        ExcelImageExportDiagnosticCodes.PrintAreaMissing,
                        "Worksheet image export requested the print area, but no worksheet print area is configured; exporting the worksheet used range instead.",
                        source));
                } else {
                    int maximumPrintAreaResults = allowMultipleResults
                        ? options.MaxPageBreakImages
                        : 2;
                    List<string> printAreaParts = SplitDefinedNameParts(
                        printArea!,
                        maximumPrintAreaResults,
                        out bool printAreaLimitExceeded);
                    if (allowMultipleResults && printAreaLimitExceeded) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPageBreakImages", options.MaxPageBreakImages, message:
                            "Multi-area worksheet print area exceeds the configured aggregate result limit of " +
                            options.MaxPageBreakImages.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                            " image results.");
                    }

                    if (printAreaParts.Count > 1) {
                        if (allowMultipleResults && TryNormalizeWorksheetImageRanges(printAreaParts, out IReadOnlyList<string>? normalizedRanges)) {
                            return ApplyManualPageBreakSplits(
                                normalizedRanges!
                                .Select(range => new WorksheetImageRangeResolution(
                                    range,
                                    new[] {
                                        ExcelImageExportDiagnosticClassifier.Create(
                                            OfficeDiagnosticSeverity.Information,
                                            ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasSplit,
                                            "Multi-area worksheet print area was exported as separate image results.",
                                            source)
                                    }))
                                .ToList()
                                .AsReadOnly(),
                                options,
                                allowMultipleResults,
                                cancellationToken);
                        }

                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasUnsupported,
                            "Multi-area worksheet print areas are not supported by single-image export; exporting the worksheet used range instead.",
                            source));
                    } else if (TryNormalizeWorksheetImageRange(printArea!, out string? normalizedPrintArea)) {
                        return ApplyManualPageBreakSplits(SingleImageRange(normalizedPrintArea!, diagnostics), options, allowMultipleResults, cancellationToken);
                    } else {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.PrintAreaUnsupported,
                            "Worksheet print area could not be parsed as a supported A1 range; exporting the worksheet used range instead.",
                            source));
                    }
                }
            }

            return ApplyManualPageBreakSplits(
                SingleImageRange(ResolveWorksheetUsedImageRange(options, cancellationToken), diagnostics),
                options,
                allowMultipleResults,
                cancellationToken);
        }

        private static IReadOnlyList<WorksheetImageRangeResolution> SingleImageRange(string range, IReadOnlyList<OfficeDiagnostic> diagnostics) =>
            new[] { new WorksheetImageRangeResolution(range, diagnostics) };

        private IReadOnlyList<WorksheetImageRangeResolution> ApplyManualPageBreakSplits(
            IReadOnlyList<WorksheetImageRangeResolution> ranges,
            ExcelImageExportOptions options,
            bool allowMultipleResults,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (options.Scope != ExcelImageExportScope.Range && ranges.Count > 0) {
                // One area asked for by address stands on its own; an image of the sheet also says what it leaves out.
                IReadOnlyList<OfficeDiagnostic> omissions = BuildSheetOmissionDiagnostics(options);
                if (omissions.Count > 0) ranges = ranges.Select((range, index) => index == 0 ? range.WithDiagnostics(omissions) : range).ToList().AsReadOnly();
            }
            if (!(options.PageBreaks == ExcelImageExportPageBreaks.Manual)) {
                return ranges;
            }

            IReadOnlyList<OfficeDiagnostic> pageDiagnostics = BuildPageLevelUnsupportedDiagnostics(
                includePrintTitlesUnsupported: !allowMultipleResults,
                includeHeaderFooterUnsupported: !allowMultipleResults || !CanRenderHeaderFooterTextChrome(
                    options.HeaderFooterDateTime ?? DateTime.Now,
                    options.Culture ?? System.Globalization.CultureInfo.CurrentCulture,
                    options.Includes(ExcelImageExportContent.HeaderFooterWorkbookPath)));
            if (!allowMultipleResults) {
                return ranges
                    .Select(range => range
                        .WithDiagnostics(pageDiagnostics)
                        .WithDiagnostic(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ManualPageBreaksSingleImageUnsupported,
                            "Manual worksheet page-break splitting was requested through a single-image export path; exporting one image for the resolved range instead.",
                            Name + "!" + range.Range)))
                    .ToList()
                    .AsReadOnly();
            }

            var splitRanges = new List<WorksheetImageRangeResolution>();
            int remainingPageResults = options.MaxPageBreakImages;
            foreach (WorksheetImageRangeResolution range in ranges) {
                cancellationToken.ThrowIfCancellationRequested();
                IReadOnlyList<string> pages = SplitRangeByManualPageBreaks(range.Range, remainingPageResults, cancellationToken);
                remainingPageResults -= pages.Count;
                if (pages.Count <= 1) {
                    splitRanges.Add(range.WithDiagnostics(pageDiagnostics));
                    continue;
                }

                foreach (string pageRange in pages) {
                    splitRanges.Add(range
                        .WithDiagnostics(pageDiagnostics)
                        .WithRangeAndDiagnostic(
                            pageRange,
                            ExcelImageExportDiagnosticClassifier.Create(
                                OfficeDiagnosticSeverity.Information,
                                ExcelImageExportDiagnosticCodes.ManualPageBreaksSplit,
                                "Manual worksheet page breaks were used to split the image export into separate results.",
                                Name + "!" + range.Range)));
                }
            }

            return splitRanges.AsReadOnly();
        }

        private IReadOnlyList<OfficeDiagnostic> BuildSheetOmissionDiagnostics(ExcelImageExportOptions options) {
            var diagnostics = new List<OfficeDiagnostic>();
            if (options.PageBreaks != ExcelImageExportPageBreaks.Manual && HasHeaderFooterContent()) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported,
                    "Page headers and footers are not drawn on an image of the whole sheet. Export page images to include them.",
                    Name + "!headerFooter"));
            }

            int controls = CountFormControls();
            if (controls > 0) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    OfficeDiagnosticCodes.FormControlsOmitted,
                    controls.ToString(System.Globalization.CultureInfo.InvariantCulture) + " form or ActiveX control(s) are not drawn, including their captions.",
                    Name));
            }
            return diagnostics;
        }

        private IReadOnlyList<OfficeDiagnostic> BuildPageLevelUnsupportedDiagnostics(bool includePrintTitlesUnsupported, bool includeHeaderFooterUnsupported) {
            var diagnostics = new List<OfficeDiagnostic>();
            ExcelPrintTitles printTitles = ReadPrintTitles();
            if (includePrintTitlesUnsupported && (printTitles.HasRows || printTitles.HasColumns)) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported,
                    "Worksheet print title rows or columns are configured, but image page output does not repeat them yet.",
                    Name + "!_xlnm.Print_Titles"));
            }

            ExcelSheetPageSetup pageSetup = PageSetup;
            if (ExcelPageSetupGeometry.HasUnsupportedFitToPageScale(pageSetup)) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.PageSetupUnsupported,
                    "Worksheet fit-to-width or fit-to-height page setup requests more than one page in a dimension, but image page output does not calculate automatic multi-page fit pagination yet.",
                    Name + "!pageSetup"));
            }

            if (includeHeaderFooterUnsupported && HasHeaderFooterContent()) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported,
                    "Worksheet headers or footers are configured, but image page output does not render page header/footer chrome yet.",
                    Name + "!headerFooter"));
            }

            return diagnostics.AsReadOnly();
        }

        private T ReadImagingMarkup<T>(Func<OfficeXmlNode, T> read) =>
            _excelDocument.TryReadOwnedWorksheet(DeferredEntry, read, out T value)
                ? value
                : read(WorksheetMetadataRoot);

        internal ExcelWorksheetGeometryIndex ReadImagingGeometry(ExcelImageExportOptions options, Func<int, double>? automaticRowHeight = null) {
            OfficeXmlNode stylesheet = _excelDocument.ReadDisplayStyles(CancellationToken.None);
            double digitWidth = ExcelColumnGeometry.GetMaximumDigitWidth(stylesheet, out _, options.Fonts);
            OfficeFontInfo? font = ExcelDocument.ReadDefaultFont(stylesheet);
            if (!_excelDocument.TryReadOwnedWorksheet(DeferredEntry,
                worksheet => ExcelWorksheetGeometryIndex.Create(worksheet, digitWidth, snapshotRows: true),
                out ExcelWorksheetGeometryIndex geometry)) {
                ExcelWorksheetGrid grid = GetOrCreateSheetData();
                geometry = ExcelWorksheetGeometryIndex.Create(grid.Metadata, grid.Root, digitWidth, snapshotRows: true);
            }
            geometry.UseExportSizes(options.ColumnWidthOverride, options.RowHeightOverride);
            // A height chosen for the export is the height of every row without one.
            if (options.RowHeightOverride == null) {
                var fitter = new Lazy<ExcelRowHeightFitter>(() => CreateImagingRowHeightFitter(options, geometry, font));
                geometry.AutomaticRowHeight = automaticRowHeight ?? (row => fitter.Value.GetHeight(row));
            }
            return geometry;
        }

        /// <summary>Sizes rows for text painted with the fonts of an image.</summary>
        private ExcelRowHeightFitter CreateImagingRowHeightFitter(ExcelImageExportOptions options, ExcelWorksheetGeometryIndex geometry, OfficeFontInfo? font) {
            var canvas = new OfficeRasterCanvas(new OfficeRasterImage(1, 1), null, options.Fonts, options.TextShapingProvider, options.TextShapingLanguage);
            // Text is measured in the pixels it is painted in.
            var measurer = new ExcelCellTextMeasurer(
                (text, size, family, style) => canvas.MeasureText(text, size * 96D / 72D, ExcelRangeImageRenderer.ResolveFontFamily(family), style) * 72D / 96D,
                null, 11D, GetWorkbookFontRowHeight(), font?.Size ?? 11D, (size, _) => size * 0.65D);
            return new ExcelRowHeightFitter(this, measurer, geometry.DefaultRowHeightPoints,
                // Text wraps in the width a hidden column is shown with, when the image shows it.
                column => (options.IncludesHidden(ExcelHiddenContent.RowsAndColumns) ? geometry.GetShownLength(column, horizontal: true) : geometry.GetColumnLength(column)).ToPoints(),
                options.Culture ?? System.Globalization.CultureInfo.InvariantCulture) {
                IndentWidth = style => ExcelRangeImageRenderer.GetIndentWidth(style, measurer.GetFontSize(style))
            };
        }

        internal IReadOnlyList<ExcelWorksheetSparklineInfo> ReadImagingSparklines() =>
            ReadImagingMarkup(ExcelWorksheetSparklineResolver.FindSparklines);

        private bool HasHeaderFooterContent() => ReadImagingMarkup(worksheet => {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode headerFooter = worksheet.Child(ns, "headerFooter");
            foreach (OfficeXmlNode element in headerFooter.Children()) {
                if (element.NamespaceId == ns && element.LocalName is ("oddHeader" or "oddFooter" or "evenHeader"
                        or "evenFooter" or "firstHeader" or "firstFooter") && !string.IsNullOrWhiteSpace(element.InnerText)) return true;
            }
            return false;
        });

        private IReadOnlyList<string> SplitRangeByManualPageBreaks(
            string range,
            int maximumPageCount,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (maximumPageCount <= 0) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPageBreakImages", null, message: "Manual page-break image output exceeds the configured aggregate result limit.");
            }

            if (!ExcelA1.TryParseRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return new[] { range };
            }

            var (rowSegments, columnSegments) = ReadImagingMarkup(worksheet => {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                var rows = BuildBoundedPageBreakSegments(firstRow, lastRow, worksheet.Child(ns, "rowBreaks"),
                    maximumPageCount, cancellationToken);
                var columns = BuildBoundedPageBreakSegments(firstColumn, lastColumn, worksheet.Child(ns, "colBreaks"),
                    maximumPageCount / rows.Count, cancellationToken);
                return (rows, columns);
            });
            if (rowSegments.Count == 1 && columnSegments.Count == 1) {
                return new[] { range };
            }

            long pageCount = (long)rowSegments.Count * columnSegments.Count;
            if (pageCount > maximumPageCount) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPageBreakImages", maximumPageCount, message: "Manual page breaks would produce " + pageCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                    " images, exceeding the configured maximum of " + maximumPageCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".");
            }

            var ranges = new List<string>((int)pageCount);
            ExcelPageOrder pageOrder = PageSetup.PageOrder ?? ExcelPageOrder.DownThenOver;
            if (pageOrder == ExcelPageOrder.OverThenDown) {
                foreach (PageBreakSegment row in rowSegments) {
                    foreach (PageBreakSegment column in columnSegments) {
                        cancellationToken.ThrowIfCancellationRequested();
                        ranges.Add(ToRange(row.Start, column.Start, row.End, column.End));
                    }
                }
            } else {
                foreach (PageBreakSegment column in columnSegments) {
                    foreach (PageBreakSegment row in rowSegments) {
                        cancellationToken.ThrowIfCancellationRequested();
                        ranges.Add(ToRange(row.Start, column.Start, row.End, column.End));
                    }
                }
            }

            return ranges.AsReadOnly();
        }

        private static IReadOnlyList<PageBreakSegment> BuildBoundedPageBreakSegments(
            int first,
            int last,
            OfficeXmlNode breaks,
            int maximumSegments,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (maximumSegments <= 0) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPageBreakImages", null, message: "Manual page-break image output exceeds the configured aggregate result limit.");
            }

            if (breaks.IsNone) {
                return new[] { new PageBreakSegment(first, last) };
            }

            int maximumBreaks = maximumSegments - 1;
            long maximumRecords = Math.Max(64L, Math.Min(100_000L, (long)maximumSegments * 4L));
            long inspectedRecords = 0L;
            var distinctBreaks = new HashSet<int>();
            foreach (OfficeXmlNode element in breaks.Children()) {
                cancellationToken.ThrowIfCancellationRequested();
                inspectedRecords++;
                if (inspectedRecords > maximumRecords) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPageBreakImages", maximumRecords, message: "Manual page-break records exceed the bounded inspection budget for image export.");
                }

                string? manualValue = element.Attribute("man");
                if (!element.Is(OfficeXmlNamespaces.SpreadsheetML, "brk") ||
                    !(string.Equals(manualValue, "1", StringComparison.Ordinal) ||
                      string.Equals(manualValue, "true", StringComparison.OrdinalIgnoreCase)) ||
                    !uint.TryParse(element.Attribute("id"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out uint rawId) ||
                    rawId > int.MaxValue) {
                    continue;
                }

                int breakAfter = (int)rawId;
                if (breakAfter < first || breakAfter >= last || !distinctBreaks.Add(breakAfter)) {
                    continue;
                }

                if (distinctBreaks.Count > maximumBreaks) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxPageBreakImages", maximumBreaks, message: "Manual page breaks exceed the configured aggregate result limit.");
                }
            }

            var segments = new List<PageBreakSegment>(distinctBreaks.Count + 1);
            int start = first;
            foreach (int breakAfter in distinctBreaks.OrderBy(value => value)) {
                segments.Add(new PageBreakSegment(start, breakAfter));
                start = breakAfter + 1;
            }

            segments.Add(new PageBreakSegment(start, last));
            return segments.AsReadOnly();
        }

        private static string ToRange(int firstRow, int firstColumn, int lastRow, int lastColumn) =>
            ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);

        private static bool TryNormalizeWorksheetImageRanges(IEnumerable<string> ranges, out IReadOnlyList<string>? normalizedRanges) {
            var normalized = new List<string>();
            foreach (string range in ranges) {
                if (!TryNormalizeWorksheetImageRange(range, out string? normalizedRange)) {
                    normalizedRanges = null;
                    return false;
                }

                normalized.Add(normalizedRange!);
            }

            normalizedRanges = normalized.AsReadOnly();
            return normalized.Count > 0;
        }

        private string ResolveWorksheetUsedImageRange(
            ExcelImageExportOptions options,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            string range = GetUsedRangeA1();
            cancellationToken.ThrowIfCancellationRequested();
            if (!ExcelA1.TryParseRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                return range;
            }

            IReadOnlyList<ExcelColumnInfo> columns = GetColumnDefinitions();
            ExcelWorksheetGeometryIndex geometry = ReadImagingGeometry(options);
            Dictionary<int, ExcelRowInfo> rows = GetRowDefinitions().ToDictionary(row => row.Index);
            cancellationToken.ThrowIfCancellationRequested();
            bool defaultRowsHidden = DefaultRowsHidden;

            void ExpandAbsolute(int x, int y, int width, int height, double rotation) {
                var bounds = OfficeGeometry.GetRotatedRectangleBounds(x, y, width, height, rotation, x + width / 2D, y + height / 2D);
                ExpandAbsoluteVisualAnchor(geometry, (int)Math.Floor(bounds.Left), (int)Math.Floor(bounds.Top),
                    (int)Math.Ceiling(bounds.Right) - (int)Math.Floor(bounds.Left),
                    (int)Math.Ceiling(bounds.Bottom) - (int)Math.Floor(bounds.Top),
                    columns, rows, options, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn);
            }

            void ExpandRotatedAnchor(int row, int column, int width, int height, int offsetX, int offsetY, double angle) {
                if (Math.Abs(angle) <= 0.0001D && offsetX >= 0 && offsetY >= 0) return;
                var bounds = OfficeGeometry.GetRotatedRectangleBounds(offsetX, offsetY, width, height, angle,
                    offsetX + width / 2D, offsetY + height / 2D);
                int left = column, top = row;
                double x = bounds.Left, y = bounds.Top;
                while (x < 0 && left > 1 && column - left < ExcelImageExportLimits.MaximumAnchorSpanCells)
                    x += ResolveVisibleColumnWidth(geometry, --left, columns, options);
                while (y < 0 && top > 1 && row - top < ExcelImageExportLimits.MaximumAnchorSpanCells) {
                    rows.TryGetValue(--top, out var definition);
                    y += ResolveVisibleRowHeight(geometry, top, definition, rows, defaultRowsHidden, options);
                }
                firstColumn = Math.Min(firstColumn, left);
                firstRow = Math.Min(firstRow, top);
                lastColumn = Math.Max(lastColumn, ResolveLastVisualColumn(geometry, column, (int)Math.Ceiling(bounds.Right), columns, options));
                lastRow = Math.Max(lastRow, ResolveLastVisualRow(geometry, row, (int)Math.Ceiling(bounds.Bottom), rows, defaultRowsHidden, options));
            }

            ExcelWorksheetGeometryIndex? hiddenCells = options.IncludesHidden(ExcelHiddenContent.RowsAndColumns) ? null : geometry;
            void ExpandCells(in ExcelVisibleDrawingAnchor cells) => ExpandVisualAnchor(geometry, cells.Row, cells.Column,
                ExcelImageExportLimits.SaturatingAddExtent(ExcelImageExportLimits.ExtentPixels(cells.Width), ExcelImageExportLimits.OffsetPixels(cells.OffsetX)),
                ExcelImageExportLimits.SaturatingAddExtent(ExcelImageExportLimits.ExtentPixels(cells.Height), ExcelImageExportLimits.OffsetPixels(cells.OffsetY)),
                columns, rows, defaultRowsHidden, options, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn,
                cells.ToColumn, cells.ToRow, ExcelImageExportLimits.OffsetPixels(cells.ToOffsetX), ExcelImageExportLimits.OffsetPixels(cells.ToOffsetY));

            if (options.Includes(ExcelImageExportContent.Images)) {
                foreach (ExcelObjectPreview preview in GetObjectPreviews()) {
                    ExcelVisibleDrawingAnchor cells = preview.ReadCellAnchor(hiddenCells, defaultRowsHidden);
                    if (!cells.IsHidden) ExpandCells(cells);
                }
                foreach (ExcelImage image in Images) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (image.HasBrokenAnchor) continue;
                    if (image.TryGetAbsoluteAnchorBounds(out OfficeLength absoluteX, out OfficeLength absoluteY, out OfficeLength absoluteWidth, out OfficeLength absoluteHeight)) {
                        ExpandAbsolute(ExcelImageExportLimits.OffsetPixels(absoluteX), ExcelImageExportLimits.OffsetPixels(absoluteY),
                            ExcelImageExportLimits.ExtentPixels(absoluteWidth), ExcelImageExportLimits.ExtentPixels(absoluteHeight), image.Rotation);
                    } else {
                        ExcelVisibleDrawingAnchor cells = image.ReadCellAnchor(hiddenCells, defaultRowsHidden);
                        if (cells.IsHidden) continue;
                        ExpandCells(cells);
                        if (image.Rotation != 0D || cells.OffsetX < OfficeLength.Zero || cells.OffsetY < OfficeLength.Zero) {
                            int offsetX = ExcelImageExportLimits.OffsetPixels(cells.OffsetX), offsetY = ExcelImageExportLimits.OffsetPixels(cells.OffsetY);
                            int width = (int)Math.Ceiling(ExcelRangeVisualSnapshotBuilder.ResolveImageWidth(geometry, options, cells.Column, columns, cells.Column, offsetX,
                                ExcelImageExportLimits.ExtentPixels(cells.Width), cells.ToColumn, ExcelImageExportLimits.OffsetPixels(cells.ToOffsetX)));
                            int height = (int)Math.Ceiling(ExcelRangeVisualSnapshotBuilder.ResolveImageHeight(geometry, options, cells.Row, rows, defaultRowsHidden, cells.Row, offsetY,
                                ExcelImageExportLimits.ExtentPixels(cells.Height), cells.ToRow, ExcelImageExportLimits.OffsetPixels(cells.ToOffsetY)));
                            if (image.IsQuarterTurned) {
                                offsetX += (width - height) / 2;
                                offsetY += (height - width) / 2;
                                (width, height) = (height, width);
                            }
                            ExpandRotatedAnchor(cells.Row, cells.Column, width, height, offsetX, offsetY, image.Rotation);
                        }
                    }
                }
            }

            if (options.Includes(ExcelImageExportContent.Charts)) {
                foreach (ExcelChart chart in DrawnCharts) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (chart.TryGetSnapshot(geometry, options.ChartRendering.Fidelity, out ExcelChartInfo snapshot)) {
                        if (chart.TryGetAbsoluteAnchorBounds(out int absoluteX, out int absoluteY, out int absoluteWidth, out int absoluteHeight)) {
                            ExpandAbsoluteVisualAnchor(geometry, absoluteX, absoluteY, absoluteWidth, absoluteHeight, columns, rows, options, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn);
                        } else if (hiddenCells == null || chart.TryPlaceInVisibleCells(geometry, defaultRowsHidden, ref snapshot)) {
                            ExpandVisualAnchor(geometry,
                                snapshot.RowIndex,
                                snapshot.ColumnIndex,
                                ExcelImageExportLimits.SaturatingAddExtent(ExcelImageExportLimits.ExtentPixels(snapshot.Width), ExcelImageExportLimits.OffsetPixels(snapshot.OffsetX)),
                                ExcelImageExportLimits.SaturatingAddExtent(ExcelImageExportLimits.ExtentPixels(snapshot.Height), ExcelImageExportLimits.OffsetPixels(snapshot.OffsetY)),
                                columns,
                                rows,
                                defaultRowsHidden,
                                options,
                                ref firstRow,
                                ref firstColumn,
                                ref lastRow,
                                ref lastColumn);
                        }
                    }
                }
            }

            if (options.Includes(ExcelImageExportContent.DrawingObjects) || options.Includes(ExcelImageExportContent.Images)) {
                foreach (ExcelWorksheetDrawingObjectInfo drawing in ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(this, leavesOutHidden: hiddenCells != null, drawsSmartArt: options.Includes(ExcelImageExportContent.DrawingObjects), image: options, automaticRowHeight: geometry.AutomaticRowHeight)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!drawing.IncludedIn(options) || !drawing.IsRenderable || drawing.HiddenAt.HasValue) continue;
                    if (drawing.Absolute is { } origin) {
                        ExpandAbsolute(origin.X, origin.Y, drawing.WidthPixels, drawing.HeightPixels, drawing.RotationDegrees);
                    } else if (drawing.CellOutline is { } outline) {
                        ExpandVisualAnchor(geometry, outline.Row, outline.Column,
                            ExcelImageExportLimits.SaturatingAddExtent(outline.Width, outline.OffsetX),
                            ExcelImageExportLimits.SaturatingAddExtent(outline.Height, outline.OffsetY),
                            columns, rows, defaultRowsHidden, options, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn,
                            outline.ToColumn, outline.ToRow, outline.ToOffsetX, outline.ToOffsetY);
                        // The frame turns about the outline's centre, as for a turned picture.
                        ExpandRotatedAnchor(outline.Row, outline.Column, outline.Height, outline.Width,
                            outline.OffsetX + (outline.Width - outline.Height) / 2, outline.OffsetY + (outline.Height - outline.Width) / 2,
                            drawing.RotationDegrees);
                    } else {
                        ExpandVisualAnchor(geometry,
                            drawing.Row,
                            drawing.Column,
                            ExcelImageExportLimits.SaturatingAddExtent(drawing.WidthPixels, drawing.OffsetXPixels),
                            ExcelImageExportLimits.SaturatingAddExtent(drawing.HeightPixels, drawing.OffsetYPixels),
                            columns,
                            rows,
                            defaultRowsHidden,
                            options,
                            ref firstRow,
                            ref firstColumn,
                            ref lastRow,
                            ref lastColumn,
                            drawing.ToColumn, drawing.ToRow, drawing.ToOffsetXPixels, drawing.ToOffsetYPixels);
                        ExpandRotatedAnchor(drawing.Row, drawing.Column, drawing.WidthPixels, drawing.HeightPixels,
                            drawing.OffsetXPixels, drawing.OffsetYPixels, drawing.RotationDegrees);
                    }
                }
            }

            return ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);
        }

        internal static bool TryNormalizeWorksheetImageRange(string range, out string? normalizedRange) {
            string withoutSheet = StripSheetPrefix(range).Replace("$", string.Empty).Trim();
            if (ExcelA1.TryParseRange(withoutSheet, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                normalizedRange = ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);
                return true;
            }

            (int Row, int Col) cell = ExcelA1.ParseCellRef(withoutSheet);
            if (cell.Row > 0 && cell.Col > 0) {
                string reference = ExcelA1.CellReference(cell.Row, cell.Col);
                normalizedRange = reference + ":" + reference;
                return true;
            }

            normalizedRange = null;
            return false;
        }

        private static void ExpandVisualAnchor(ExcelWorksheetGeometryIndex geometry,
            int rowIndex,
            int columnIndex,
            int widthPixels,
            int heightPixels,
            IReadOnlyList<ExcelColumnInfo> columns,
            IReadOnlyDictionary<int, ExcelRowInfo> rows,
            bool defaultRowsHidden,
            ExcelImageExportOptions options,
            ref int firstRow,
            ref int firstColumn,
            ref int lastRow,
            ref int lastColumn,
            int? toColumn = null,
            int? toRow = null,
            int toOffsetX = 0,
            int toOffsetY = 0) {
            if (rowIndex <= 0 || columnIndex <= 0) {
                return;
            }

            firstRow = Math.Min(firstRow, rowIndex);
            firstColumn = Math.Min(firstColumn, columnIndex);
            lastRow = Math.Max(lastRow, ResolveVisualMarkerLastRow(geometry, toRow, toOffsetY, rowIndex, heightPixels, rows, defaultRowsHidden, options));
            lastColumn = Math.Max(lastColumn, ResolveVisualMarkerLastColumn(geometry, toColumn, toOffsetX, columnIndex, widthPixels, columns, options));
        }

        private static void ExpandAbsoluteVisualAnchor(ExcelWorksheetGeometryIndex geometry,
            int xPixels,
            int yPixels,
            int widthPixels,
            int heightPixels,
            IReadOnlyList<ExcelColumnInfo> columns,
            IReadOnlyDictionary<int, ExcelRowInfo> rows,
            ExcelImageExportOptions options,
            ref int firstRow,
            ref int firstColumn,
            ref int lastRow,
            ref int lastColumn) {
            int startColumn = ResolveColumnAtAbsoluteOffset(geometry, ExcelImageExportLimits.ClampAbsoluteOffsetPixels(xPixels), columns, options);
            int endColumn = ResolveColumnAtAbsoluteOffset(geometry, ExcelImageExportLimits.SaturatingAddAbsoluteOffset(xPixels, widthPixels), columns, options);
            int startRow = ResolveRowAtAbsoluteOffset(geometry, ExcelImageExportLimits.ClampAbsoluteOffsetPixels(yPixels), rows, options);
            int endRow = ResolveRowAtAbsoluteOffset(geometry, ExcelImageExportLimits.SaturatingAddAbsoluteOffset(yPixels, heightPixels), rows, options);
            firstColumn = Math.Min(firstColumn, startColumn);
            lastColumn = Math.Max(lastColumn, endColumn);
            firstRow = Math.Min(firstRow, startRow);
            lastRow = Math.Max(lastRow, endRow);
        }

        private static int ResolveColumnAtAbsoluteOffset(ExcelWorksheetGeometryIndex geometry, int offsetPixels, IReadOnlyList<ExcelColumnInfo> columns, ExcelImageExportOptions options) {
            offsetPixels = ExcelImageExportLimits.ClampAbsoluteOffsetPixels(offsetPixels);
            double cursor = 0D;
            int maximumColumn = Math.Min(16384, ExcelImageExportLimits.MaximumAnchorSpanCells);
            for (int column = 1; column <= maximumColumn; column++) {
                ExcelColumnInfo? definition = columns.FirstOrDefault(item => column >= item.StartIndex && column <= item.EndIndex);
                double width = ResolveColumnWidth(geometry, definition);
                if (definition?.Hidden == true && !options.IncludesHidden(ExcelHiddenContent.RowsAndColumns)) {
                    width = 0D;
                }

                if (cursor + width >= offsetPixels) {
                    return column;
                }

                cursor += width;
            }

            return maximumColumn;
        }

        private static int ResolveRowAtAbsoluteOffset(ExcelWorksheetGeometryIndex geometry, int offsetPixels, IReadOnlyDictionary<int, ExcelRowInfo> rows, ExcelImageExportOptions options) {
            offsetPixels = ExcelImageExportLimits.ClampAbsoluteOffsetPixels(offsetPixels);
            double cursor = 0D;
            int maximumRow = Math.Min(1048576, ExcelImageExportLimits.MaximumAnchorSpanCells);
            for (int row = 1; row <= maximumRow; row++) {
                rows.TryGetValue(row, out ExcelRowInfo? definition);
                double height = ResolveRowHeight(geometry, row, definition);
                if (definition?.Hidden == true && !options.IncludesHidden(ExcelHiddenContent.RowsAndColumns)) {
                    height = 0D;
                }

                if (cursor + height >= offsetPixels) {
                    return row;
                }

                cursor += height;
            }

            return maximumRow;
        }

        private static int ResolveLastVisualColumn(ExcelWorksheetGeometryIndex geometry, int startColumn, int widthPixels, IReadOnlyList<ExcelColumnInfo> columns, ExcelImageExportOptions options) {
            double remaining = Math.Max(1D, ExcelImageExportLimits.ClampExtentPixels(widthPixels));
            int column = startColumn;
            int stopColumn = Math.Min(16384, startColumn + ExcelImageExportLimits.MaximumAnchorSpanCells);
            while (column < stopColumn) {
                remaining -= ResolveVisibleColumnWidth(geometry, column, columns, options);
                if (remaining <= 0D) {
                    return column;
                }

                column++;
            }

            return column;
        }

        private static int ResolveLastVisualRow(ExcelWorksheetGeometryIndex geometry, int startRow, int heightPixels, IReadOnlyDictionary<int, ExcelRowInfo> rows, bool defaultRowsHidden, ExcelImageExportOptions options) {
            double remaining = Math.Max(1D, ExcelImageExportLimits.ClampExtentPixels(heightPixels));
            int row = startRow;
            int stopRow = Math.Min(1048576, startRow + ExcelImageExportLimits.MaximumAnchorSpanCells);
            while (row < stopRow) {
                rows.TryGetValue(row, out ExcelRowInfo? definition);
                remaining -= ResolveVisibleRowHeight(geometry, row, definition, rows, defaultRowsHidden, options);
                if (remaining <= 0D) {
                    return row;
                }

                row++;
            }

            return row;
        }

        private static bool IsHiddenRow(int rowIndex, IReadOnlyDictionary<int, ExcelRowInfo> rows, bool defaultRowsHidden) =>
            rows.TryGetValue(rowIndex, out ExcelRowInfo? definition) ? definition.Hidden : defaultRowsHidden;

        private static double ResolveVisibleColumnWidth(ExcelWorksheetGeometryIndex geometry, int column, IReadOnlyList<ExcelColumnInfo> columns, ExcelImageExportOptions options) {
            ExcelColumnInfo? definition = columns.FirstOrDefault(item => column >= item.StartIndex && column <= item.EndIndex);
            if (definition?.Hidden == true && !options.IncludesHidden(ExcelHiddenContent.RowsAndColumns)) {
                return 0D;
            }

            return ResolveColumnWidth(geometry, definition);
        }

        private static double ResolveVisibleRowHeight(ExcelWorksheetGeometryIndex geometry, int rowIndex, ExcelRowInfo? definition, IReadOnlyDictionary<int, ExcelRowInfo> rows, bool defaultRowsHidden, ExcelImageExportOptions options) {
            if (IsHiddenRow(rowIndex, rows, defaultRowsHidden) && !options.IncludesHidden(ExcelHiddenContent.RowsAndColumns)) {
                return 0D;
            }

            return ResolveRowHeight(geometry, rowIndex, definition);
        }

        private static double ResolveColumnWidth(ExcelWorksheetGeometryIndex geometry, ExcelColumnInfo? definition) {
            return geometry.GetShownLength(definition?.StartIndex ?? 0, horizontal: true).ToPixels();
        }

        private static double ResolveRowHeight(ExcelWorksheetGeometryIndex geometry, int rowIndex, ExcelRowInfo? definition) {
            if (definition?.StoredHeight == null) {
                return geometry.GetUnstoredRowHeightPoints(rowIndex) * 96D / 72D;
            }

            return Math.Max(1D, OfficeRounding.Round(definition.StoredHeight.Value * 96D / 72D, 2));
        }

        internal sealed class WorksheetImageRangeResolution {
            internal WorksheetImageRangeResolution(string range, IReadOnlyList<OfficeDiagnostic> diagnostics) {
                Range = range;
                Diagnostics = diagnostics;
            }

            internal string Range { get; }
            internal IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }

            internal WorksheetImageRangeResolution WithDiagnostic(OfficeDiagnostic diagnostic) =>
                WithRangeAndDiagnostic(Range, diagnostic);

            internal WorksheetImageRangeResolution WithDiagnostics(IReadOnlyList<OfficeDiagnostic> diagnostics) {
                if (diagnostics.Count == 0) {
                    return this;
                }

                var combined = new List<OfficeDiagnostic>(Diagnostics.Count + diagnostics.Count);
                combined.AddRange(Diagnostics);
                combined.AddRange(diagnostics);
                return new WorksheetImageRangeResolution(Range, combined.AsReadOnly());
            }

            internal WorksheetImageRangeResolution WithRangeAndDiagnostic(string range, OfficeDiagnostic diagnostic) {
                var diagnostics = new List<OfficeDiagnostic>(Diagnostics.Count + 1);
                diagnostics.AddRange(Diagnostics);
                diagnostics.Add(diagnostic);
                return new WorksheetImageRangeResolution(range, diagnostics.AsReadOnly());
            }
        }

        private readonly struct PageBreakSegment {
            internal PageBreakSegment(int start, int end) {
                Start = start;
                End = end;
            }

            internal int Start { get; }
            internal int End { get; }
        }
    }
}
