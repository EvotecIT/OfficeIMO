using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Creates a format-neutral visual snapshot for a worksheet range or the used range.
        /// </summary>
        public ExcelRangeVisualInfo CreateVisualSnapshot(ExcelImageExportOptions? options = null) {
            ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
            WorksheetImageRangeResolution range = ResolveWorksheetImageRanges(resolved, allowMultipleResults: false)[0];
            return ExcelRangeVisualSnapshotBuilder.Build(this, range.Range, resolved, range.Diagnostics);
        }

        /// <summary>
        /// Exports a worksheet range or used range as a supported raster format or SVG.
        /// </summary>
        public OfficeImageExportResult ToImage(
            OfficeImageExportFormat format,
            ExcelImageExportOptions? options = null,
            CancellationToken cancellationToken = default) {
            ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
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

        /// <summary>
        /// Exports one or more worksheet image results. Multi-area print areas and manual page-break splits are returned as separate images when requested.
        /// </summary>
        public IReadOnlyList<OfficeImageExportResult> ToImages(OfficeImageExportFormat format, ExcelImageExportOptions? options = null) {
            var results = new List<OfficeImageExportResult>();
            ToImages(format, results.Add, options);
            return results.AsReadOnly();
        }

        /// <summary>Streams worksheet image parts to a consumer without retaining earlier payloads.</summary>
        public void ToImages(
            OfficeImageExportFormat format,
            OfficeImageExportConsumer consumer,
            ExcelImageExportOptions? options = null,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(consumer);
            ExcelImageExportOptions resolved = NormalizeWorksheetOptions(options);
            ExportImagesCore(format, consumer, resolved, cancellationToken, null);
        }

        internal void ExportImagesCore(
            OfficeImageExportFormat format,
            OfficeImageExportConsumer consumer,
            ExcelImageExportOptions resolved,
            CancellationToken cancellationToken,
            OfficeImageExportEncodingBudget? encodingBudget) {
            IReadOnlyList<WorksheetImageRangeResolution>? ranges = null;
            ExcelHeaderFooterInfo? headerFooterSnapshot = null;
            long headerFooterSourceImageBytes = 0L;
            encodingBudget ??= new OfficeImageExportEncodingBudget(resolved.MaximumTotalEncodedBytes);
            OfficeImageExportBatchProcessor.RunWithPreflight(
                resolved,
                operationCancellationToken => {
                    ranges = ResolveWorksheetImageRanges(
                        resolved,
                        allowMultipleResults: true,
                        operationCancellationToken);
                    operationCancellationToken.ThrowIfCancellationRequested();
                    headerFooterSnapshot = resolved.SplitByManualPageBreaks
                        ? GetHeaderFooter(resolved.MaximumTotalSourceImageBytes)
                        : null;
                    operationCancellationToken.ThrowIfCancellationRequested();
                    headerFooterSourceImageBytes = headerFooterSnapshot?.SourceImageByteCount ?? 0L;
                    return ranges.Count;
                },
                (accept, operationCancellationToken) => {
                    IReadOnlyList<WorksheetImageRangeResolution> resolvedRanges = ranges!;
                    for (int index = 0; index < resolvedRanges.Count; index++) {
                        operationCancellationToken.ThrowIfCancellationRequested();
                        var sourceImageBudget = new ExcelSourceImageBudget(resolved.MaximumTotalSourceImageBytes);
                        sourceImageBudget.Consume(headerFooterSourceImageBytes);
                        accept(RenderWorksheetImageResult(
                            format,
                            resolvedRanges[index],
                            resolved,
                            headerFooterSnapshot,
                            sourceImageBudget,
                            index + 1,
                            resolvedRanges.Count,
                            operationCancellationToken,
                            encodingBudget));
                    }
                },
                consumer,
                cancellationToken);
        }

        internal int GetImageExportResultCount(
            ExcelImageExportOptions options,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(options);
            options.Validate();
            cancellationToken.ThrowIfCancellationRequested();
            return ResolveWorksheetImageRanges(options, allowMultipleResults: true, cancellationToken).Count;
        }

        private static ExcelImageExportOptions NormalizeWorksheetOptions(ExcelImageExportOptions? options) {
            ExcelImageExportOptions resolved = options?.Clone() ?? new ExcelImageExportOptions();
            resolved.ConditionalFormattingDate ??= DateTime.Today;
            resolved.HeaderFooterDateTime ??= DateTime.Now;
            resolved.Validate();

            return resolved;
        }

        private IReadOnlyList<WorksheetImageRangeResolution> ResolveWorksheetImageRanges(
            ExcelImageExportOptions options,
            bool allowMultipleResults,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.IsNullOrWhiteSpace(options.Range)) {
                if (TryNormalizeWorksheetImageRange(options.Range!, out string? normalizedRange)) {
                    return ApplyManualPageBreakSplits(
                        SingleImageRange(normalizedRange!, Array.Empty<OfficeImageExportDiagnostic>()),
                        options,
                        allowMultipleResults,
                        cancellationToken);
                }

                throw new ArgumentException("Worksheet image export range must be a supported A1 cell or range reference.", nameof(options));
            }

            var diagnostics = new List<OfficeImageExportDiagnostic>();
            if (options.UsePrintArea) {
                string? printArea = GetPrintAreaText();
                cancellationToken.ThrowIfCancellationRequested();
                string source = Name + "!_xlnm.Print_Area";
                if (string.IsNullOrWhiteSpace(printArea)) {
                    diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                        OfficeImageExportDiagnosticSeverity.Info,
                        ExcelImageExportDiagnosticCodes.PrintAreaMissing,
                        "Worksheet image export requested the print area, but no worksheet print area is configured; exporting the worksheet used range instead.",
                        source));
                } else {
                    int maximumPrintAreaResults = allowMultipleResults
                        ? options.MaximumPageBreakImages
                        : 2;
                    List<string> printAreaParts = SplitDefinedNameParts(
                        printArea!,
                        maximumPrintAreaResults,
                        out bool printAreaLimitExceeded);
                    if (allowMultipleResults && printAreaLimitExceeded) {
                        throw new InvalidOperationException(
                            "Multi-area worksheet print area exceeds the configured aggregate result limit of " +
                            options.MaximumPageBreakImages.ToString(System.Globalization.CultureInfo.InvariantCulture) +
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
                                            OfficeImageExportDiagnosticSeverity.Info,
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
                            OfficeImageExportDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasUnsupported,
                            "Multi-area worksheet print areas are not supported by single-image export; exporting the worksheet used range instead.",
                            source));
                    } else if (TryNormalizeWorksheetImageRange(printArea!, out string? normalizedPrintArea)) {
                        return ApplyManualPageBreakSplits(SingleImageRange(normalizedPrintArea!, diagnostics), options, allowMultipleResults, cancellationToken);
                    } else {
                        diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeImageExportDiagnosticSeverity.Warning,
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

        private static IReadOnlyList<WorksheetImageRangeResolution> SingleImageRange(string range, IReadOnlyList<OfficeImageExportDiagnostic> diagnostics) =>
            new[] { new WorksheetImageRangeResolution(range, diagnostics) };

        private IReadOnlyList<WorksheetImageRangeResolution> ApplyManualPageBreakSplits(
            IReadOnlyList<WorksheetImageRangeResolution> ranges,
            ExcelImageExportOptions options,
            bool allowMultipleResults,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!options.SplitByManualPageBreaks) {
                return ranges;
            }

            IReadOnlyList<OfficeImageExportDiagnostic> pageDiagnostics = BuildPageLevelUnsupportedDiagnostics(
                includePrintTitlesUnsupported: !allowMultipleResults,
                includeHeaderFooterUnsupported: !allowMultipleResults || !CanRenderHeaderFooterTextChrome(
                    options.HeaderFooterDateTime ?? DateTime.Now,
                    options.IncludeWorkbookPathInHeaderFooter));
            if (!allowMultipleResults) {
                return ranges
                    .Select(range => range
                        .WithDiagnostics(pageDiagnostics)
                        .WithDiagnostic(ExcelImageExportDiagnosticClassifier.Create(
                            OfficeImageExportDiagnosticSeverity.Warning,
                            ExcelImageExportDiagnosticCodes.ManualPageBreaksSingleImageUnsupported,
                            "Manual worksheet page-break splitting was requested through a single-image export path; exporting one image for the resolved range instead.",
                            Name + "!" + range.Range)))
                    .ToList()
                    .AsReadOnly();
            }

            var splitRanges = new List<WorksheetImageRangeResolution>();
            int remainingPageResults = options.MaximumPageBreakImages;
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
                                OfficeImageExportDiagnosticSeverity.Info,
                                ExcelImageExportDiagnosticCodes.ManualPageBreaksSplit,
                                "Manual worksheet page breaks were used to split the image export into separate results.",
                                Name + "!" + range.Range)));
                }
            }

            return splitRanges.AsReadOnly();
        }

        private IReadOnlyList<OfficeImageExportDiagnostic> BuildPageLevelUnsupportedDiagnostics(bool includePrintTitlesUnsupported, bool includeHeaderFooterUnsupported) {
            var diagnostics = new List<OfficeImageExportDiagnostic>();
            ExcelPrintTitles printTitles = ReadPrintTitles();
            if (includePrintTitlesUnsupported && (printTitles.HasRows || printTitles.HasColumns)) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeImageExportDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported,
                    "Worksheet print title rows or columns are configured, but image page output does not repeat them yet.",
                    Name + "!_xlnm.Print_Titles"));
            }

            ExcelSheetPageSetup pageSetup = PageSetup;
            if (ExcelPageSetupGeometry.HasUnsupportedFitToPageScale(pageSetup)) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeImageExportDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.PageSetupUnsupported,
                    "Worksheet fit-to-width or fit-to-height page setup requests more than one page in a dimension, but image page output does not calculate automatic multi-page fit pagination yet.",
                    Name + "!pageSetup"));
            }

            if (includeHeaderFooterUnsupported && HasHeaderFooterContent()) {
                diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
                    OfficeImageExportDiagnosticSeverity.Warning,
                    ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported,
                    "Worksheet headers or footers are configured, but image page output does not render page header/footer chrome yet.",
                    Name + "!headerFooter"));
            }

            return diagnostics.AsReadOnly();
        }

        private T ReadImagingMarkup<T>(Func<OfficeXmlNode, T> read) =>
            _excelDocument.TryReadOwnedWorksheet(DeferredEntry, read, out T value)
                ? value
                : read(OfficeXmlNode.FromSdk(WorksheetRoot));

        internal ExcelWorksheetGeometryIndex ReadImagingGeometry(OfficeFontFaceCollection? fonts) {
            OfficeXmlNode stylesheet = _excelDocument.ReadDisplayStyles(CancellationToken.None);
            double digitWidth = ExcelColumnGeometry.GetMaximumDigitWidth(stylesheet, out _, fonts);
            if (_excelDocument.TryReadOwnedWorksheet(DeferredEntry,
                worksheet => ExcelWorksheetGeometryIndex.Create(worksheet, digitWidth, snapshotRows: true),
                out ExcelWorksheetGeometryIndex geometry)) return geometry;
            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            return ExcelWorksheetGeometryIndex.Create(grid.Metadata, grid.Root, digitWidth, snapshotRows: true);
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
                throw new InvalidOperationException(
                    "Manual page-break image output exceeds the configured aggregate result limit.");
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
                throw new InvalidOperationException(
                    "Manual page breaks would produce " + pageCount.ToString(System.Globalization.CultureInfo.InvariantCulture) +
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
                throw new InvalidOperationException(
                    "Manual page-break image output exceeds the configured aggregate result limit.");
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
                    throw new InvalidOperationException(
                        "Manual page-break records exceed the bounded inspection budget for image export.");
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
                    throw new InvalidOperationException(
                        "Manual page breaks exceed the configured aggregate result limit.");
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
            ExcelWorksheetGeometryIndex geometry = ReadImagingGeometry(options.Fonts);
            Dictionary<int, ExcelRowInfo> rows = GetRowDefinitions().ToDictionary(row => row.Index);
            cancellationToken.ThrowIfCancellationRequested();
            bool defaultRowsHidden = DefaultRowsHidden;
            if (options.IncludeImages) {
                foreach (ExcelImage image in Images) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (image.TryGetAbsoluteAnchorBounds(out OfficeLength absoluteX, out OfficeLength absoluteY, out OfficeLength absoluteWidth, out OfficeLength absoluteHeight)) {
                        ExpandAbsoluteVisualAnchor(geometry, ExcelImageExportLimits.AbsoluteOffsetPixels(absoluteX), ExcelImageExportLimits.AbsoluteOffsetPixels(absoluteY), ExcelImageExportLimits.ExtentPixels(absoluteWidth), ExcelImageExportLimits.ExtentPixels(absoluteHeight), columns, rows, options, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn);
                    } else if (options.IncludeHidden || !IsHiddenAnchor(image.RowIndex, image.ColumnIndex, rows, defaultRowsHidden, columns)) {
                        ExpandVisualAnchor(geometry,
                            image.RowIndex,
                            image.ColumnIndex,
                            ExcelImageExportLimits.SaturatingAddExtent(ExcelImageExportLimits.ImageExtentPixels(image, horizontal: true), ExcelImageExportLimits.OffsetPixels(image.OffsetX)),
                            ExcelImageExportLimits.SaturatingAddExtent(ExcelImageExportLimits.ImageExtentPixels(image, horizontal: false), ExcelImageExportLimits.OffsetPixels(image.OffsetY)),
                            columns,
                            rows,
                            defaultRowsHidden,
                            options,
                            ref firstRow,
                            ref firstColumn,
                            ref lastRow,
                            ref lastColumn,
                            image.ToColumnIndex, image.ToRowIndex, ExcelImageExportLimits.OffsetPixels(image.ToOffsetX), ExcelImageExportLimits.OffsetPixels(image.ToOffsetY));
                    }
                }
            }

            if (options.IncludeCharts) {
                foreach (ExcelChart chart in Charts) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (chart.TryGetSnapshot(out ExcelChartInfo snapshot)) {
                        if (chart.TryGetAbsoluteAnchorBounds(out int absoluteX, out int absoluteY, out int absoluteWidth, out int absoluteHeight)) {
                            ExpandAbsoluteVisualAnchor(geometry, absoluteX, absoluteY, absoluteWidth, absoluteHeight, columns, rows, options, ref firstRow, ref firstColumn, ref lastRow, ref lastColumn);
                        } else if (options.IncludeHidden || !IsHiddenAnchor(snapshot.RowIndex, snapshot.ColumnIndex, rows, defaultRowsHidden, columns)) {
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

            if (options.IncludeDrawingObjects) {
                foreach (ExcelWorksheetDrawingObjectInfo drawing in ExcelWorksheetDrawingObjectResolver.FindDrawingObjects(this)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (drawing.IsRenderable && (options.IncludeHidden || !IsHiddenAnchor(drawing.Row, drawing.Column, rows, defaultRowsHidden, columns))) {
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
                    }
                }
            }

            return ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(lastRow, lastColumn);
        }

        private static bool TryNormalizeWorksheetImageRange(string range, out string? normalizedRange) {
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
            lastRow = Math.Max(lastRow, ResolveVisualMarkerLastRow(toRow, toOffsetY, rowIndex, heightPixels, rows, defaultRowsHidden, options));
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
            int startRow = ResolveRowAtAbsoluteOffset(ExcelImageExportLimits.ClampAbsoluteOffsetPixels(yPixels), rows, options);
            int endRow = ResolveRowAtAbsoluteOffset(ExcelImageExportLimits.SaturatingAddAbsoluteOffset(yPixels, heightPixels), rows, options);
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
                double width = ResolveColumnWidth(geometry, definition, options);
                if (definition?.Hidden == true && !options.IncludeHidden) {
                    width = 0D;
                }

                if (cursor + width >= offsetPixels) {
                    return column;
                }

                cursor += width;
            }

            return maximumColumn;
        }

        private static int ResolveRowAtAbsoluteOffset(int offsetPixels, IReadOnlyDictionary<int, ExcelRowInfo> rows, ExcelImageExportOptions options) {
            offsetPixels = ExcelImageExportLimits.ClampAbsoluteOffsetPixels(offsetPixels);
            double cursor = 0D;
            int maximumRow = Math.Min(1048576, ExcelImageExportLimits.MaximumAnchorSpanCells);
            for (int row = 1; row <= maximumRow; row++) {
                rows.TryGetValue(row, out ExcelRowInfo? definition);
                double height = ResolveRowHeight(definition, options);
                if (definition?.Hidden == true && !options.IncludeHidden) {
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

        private static int ResolveLastVisualRow(int startRow, int heightPixels, IReadOnlyDictionary<int, ExcelRowInfo> rows, bool defaultRowsHidden, ExcelImageExportOptions options) {
            double remaining = Math.Max(1D, ExcelImageExportLimits.ClampExtentPixels(heightPixels));
            int row = startRow;
            int stopRow = Math.Min(1048576, startRow + ExcelImageExportLimits.MaximumAnchorSpanCells);
            while (row < stopRow) {
                rows.TryGetValue(row, out ExcelRowInfo? definition);
                remaining -= ResolveVisibleRowHeight(row, definition, rows, defaultRowsHidden, options);
                if (remaining <= 0D) {
                    return row;
                }

                row++;
            }

            return row;
        }

        private static bool IsHiddenAnchor(int rowIndex, int columnIndex, IReadOnlyDictionary<int, ExcelRowInfo> rows, bool defaultRowsHidden, IReadOnlyList<ExcelColumnInfo> columns) =>
            IsHiddenRow(rowIndex, rows, defaultRowsHidden) || IsHiddenColumn(columnIndex, columns);

        private static bool IsHiddenRow(int rowIndex, IReadOnlyDictionary<int, ExcelRowInfo> rows, bool defaultRowsHidden) =>
            rows.TryGetValue(rowIndex, out ExcelRowInfo? definition) ? definition.Hidden : defaultRowsHidden;

        private static bool IsHiddenColumn(int columnIndex, IReadOnlyList<ExcelColumnInfo> columns) =>
            columns.Any(definition => definition.Hidden && columnIndex >= definition.StartIndex && columnIndex <= definition.EndIndex);

        private static double ResolveVisibleColumnWidth(ExcelWorksheetGeometryIndex geometry, int column, IReadOnlyList<ExcelColumnInfo> columns, ExcelImageExportOptions options) {
            ExcelColumnInfo? definition = columns.FirstOrDefault(item => column >= item.StartIndex && column <= item.EndIndex);
            if (definition?.Hidden == true && !options.IncludeHidden) {
                return 0D;
            }

            return ResolveColumnWidth(geometry, definition, options);
        }

        private static double ResolveVisibleRowHeight(int rowIndex, ExcelRowInfo? definition, IReadOnlyDictionary<int, ExcelRowInfo> rows, bool defaultRowsHidden, ExcelImageExportOptions options) {
            if (IsHiddenRow(rowIndex, rows, defaultRowsHidden) && !options.IncludeHidden) {
                return 0D;
            }

            return ResolveRowHeight(definition, options);
        }

        private static double ResolveColumnWidth(ExcelWorksheetGeometryIndex geometry, ExcelColumnInfo? definition, ExcelImageExportOptions options) {
            return geometry.GetExportColumnWidthPixels(definition?.StartIndex ?? 0, options.DefaultColumnWidth.ToPixels());
        }

        private static double ResolveRowHeight(ExcelRowInfo? definition, ExcelImageExportOptions options) {
            if (definition?.StoredHeight== null) {
                return options.DefaultRowHeight.ToPixels();
            }

            return Math.Max(1D, OfficeRounding.Round(definition.StoredHeight.Value * 96D / 72D, 2));
        }

        private sealed class WorksheetImageRangeResolution {
            internal WorksheetImageRangeResolution(string range, IReadOnlyList<OfficeImageExportDiagnostic> diagnostics) {
                Range = range;
                Diagnostics = diagnostics;
            }

            internal string Range { get; }
            internal IReadOnlyList<OfficeImageExportDiagnostic> Diagnostics { get; }

            internal WorksheetImageRangeResolution WithDiagnostic(OfficeImageExportDiagnostic diagnostic) =>
                WithRangeAndDiagnostic(Range, diagnostic);

            internal WorksheetImageRangeResolution WithDiagnostics(IReadOnlyList<OfficeImageExportDiagnostic> diagnostics) {
                if (diagnostics.Count == 0) {
                    return this;
                }

                var combined = new List<OfficeImageExportDiagnostic>(Diagnostics.Count + diagnostics.Count);
                combined.AddRange(Diagnostics);
                combined.AddRange(diagnostics);
                return new WorksheetImageRangeResolution(Range, combined.AsReadOnly());
            }

            internal WorksheetImageRangeResolution WithRangeAndDiagnostic(string range, OfficeImageExportDiagnostic diagnostic) {
                var diagnostics = new List<OfficeImageExportDiagnostic>(Diagnostics.Count + 1);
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
