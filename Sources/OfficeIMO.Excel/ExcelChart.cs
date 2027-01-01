using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Represents a chart on a worksheet or a chart sheet.
    /// </summary>
    public sealed partial class ExcelChart {
        // A worksheet chart tracks its frame through a drawing handle; a chart sheet chart resolves its sheet's only frame.
        private readonly ExcelDrawingHandle? _drawingHandle;
        private readonly ExcelChartSheet? _chartSheet;
        /// <summary>The chart's <c>xdr:graphicFrame</c> in the worksheet or chart sheet drawing.</summary>
        private OfficeXmlNode FrameNode => _chartSheet != null ? _chartSheet.Frame : _drawingHandle!.Element;
        /// <summary>The worksheet or chart sheet drawing part that holds the frame.</summary>
        private ExcelPartRef DrawingsPartRef => _chartSheet != null ? _chartSheet.DrawingPart : _drawingHandle!.Part;
        private readonly ExcelDocument _document;
        private string _sheetName => _chartSheet != null ? _chartSheet.Name : _drawingHandle!.Sheet.Name;
        private string _lastKnownSheetName;
        private ExcelChartDataRange? _dataRange;
        // Converters that count the cells themselves read larger charts.
        private long _maximumDataPoints = ExcelChartUtils.MaxChartDataPoints;
        private bool _dataRangeNeedsRefresh;
        // Set for an Excel 2016 (ChartEx) chart, which has its own part and supports a subset of the members.
        private readonly ExcelChartExPart? _chartEx;

        internal ExcelChart(OfficeXmlNode frame, ExcelPartRef drawingsPart, ExcelSheet sheet, ExcelChartDataRange? dataRange = null) {
            ArgumentNullException.ThrowIfNull(sheet);
            _document = sheet.Document;
            _lastKnownSheetName = sheet.Name;
            _dataRange = dataRange;
            _drawingHandle = new ExcelDrawingHandle(frame, drawingsPart, sheet, RefreshDataRangeAfterReload);
        }

        internal ExcelChart(ExcelChartExPart chartEx) : this(chartEx.Frame, chartEx.DrawingsPart, chartEx.Sheet, chartEx.DataRange) {
            _chartEx = chartEx;
        }

        /// <summary>
        /// Gets whether the chart uses the Excel 2016 chart format (funnel, waterfall, histogram, Pareto, box-and-whisker,
        /// treemap and sunburst). These charts support the name, placement, title, data and accessibility members; the
        /// series, axis, label and style members of classic charts throw <see cref="NotSupportedException"/>.
        /// </summary>
        public bool IsExcel2016Chart => _chartEx != null;

        internal bool IsFrame(OfficeXmlNode frame) => FrameNode == frame;

        /// <summary>The chart type of an Excel 2016 chart, or null for a layout without one or a classic chart.</summary>
        internal OfficeChartType? ChartExType => _chartEx?.ChartType;

        internal ExcelChart(ExcelChartSheet chartSheet) {
            _chartSheet = chartSheet;
            _document = chartSheet.Document;
            _lastKnownSheetName = chartSheet.Name;
        }

        /// <summary>
        /// Gets the chart sheet this chart fills, or null for a chart on a worksheet.
        /// </summary>
        public ExcelChartSheet? ChartSheet => _chartSheet;

        /// <summary>The worksheet a worksheet chart is drawn on; null for a chart sheet chart.</summary>
        internal ExcelSheet? HostWorksheet => _drawingHandle?.Sheet;

        internal ExcelDocument Document => _document;

        /// <summary>The chart part, for moving the chart to a chart sheet.</summary>
        internal ExcelPartRef ChartPart => ChartPartRef();

        /// <summary>The frame and drawing part, for moving the chart to a chart sheet.</summary>
        internal (OfficeXmlNode Frame, ExcelPartRef Drawing) DrawingLocation => (FrameNode, DrawingsPartRef);

        // The worksheet unqualified chart references resolve on: the data's sheet, the chart's worksheet, or for a chart
        // sheet without a known data range the first worksheet.
        private ExcelSheet DataContextSheet(ExcelChartDataRange? range) {
            if (range != null) return _document[range.SheetName];
            if (_drawingHandle != null) return _document[_drawingHandle.Sheet.Name];
            return _document.Sheets.Count > 0 ? _document.Sheets[0] : throw new InvalidOperationException("The workbook has no worksheet.");
        }

        /// <summary>
        /// Removes the chart from its worksheet, with its chart part and any data OfficeIMO stored for it on the hidden
        /// chart data sheet. To remove a chart that fills a chart sheet, remove the chart sheet.
        /// </summary>
        /// <exception cref="InvalidOperationException">The chart fills a chart sheet.</exception>
        public void Remove() {
            if (_chartSheet != null) throw new InvalidOperationException("The chart fills a chart sheet. Remove the chart sheet instead.");
            if (_chartEx != null) {
                _chartEx.Remove();
                return;
            }
            ExcelChartDataRange? range = DataRange;
            ExcelSheet sheet = _drawingHandle!.Sheet;
            sheet.RemoveDrawingContent(() => (FrameNode, DrawingsPartRef));
            if (range != null) Locking.ExecuteWrite(_document.EnsureLock(), () => _document.ReleaseOwnedChartDataRange(range));
        }

        /// <summary>
        /// Re-reads the data range from the reloaded chart part on next use, so a save does not parse every chart again.
        /// </summary>
        private void RefreshDataRangeAfterReload() => _dataRangeNeedsRefresh = true;

        /// <summary>
        /// Gets or sets the chart name (non-visual drawing name).
        /// </summary>
        public string Name {
            get => _chartEx != null ? _chartEx.Name : DrawingProperties.Attribute("name") ?? string.Empty;
            set {
                if (_chartEx != null) {
                    _chartEx.Name = value ?? string.Empty;
                    return;
                }
                OfficeXmlNode props = DrawingProperties;
                if (props.Exists) {
                    props.SetAttribute("name", value ?? string.Empty);
                    DrawingsPartRef.SaveRoot();
                    MarkChartDirty();
                }
            }
        }

        /// <summary>
        /// Gets the chart data range when it is known, including the worksheet range a saved chart references.
        /// </summary>
        public ExcelChartDataRange? DataRange {
            get {
                if (_chartEx != null) return _chartEx.DataRange;
                // Resolving the part also refreshes a range invalidated by a save.
                ExcelPartRef chartPart = ChartPartRef();
                return _dataRange ?? ExcelChartUtils.TryExtractDataRange(chartPart, chartDataSheet: _document.GetOwnedChartDataSheetName());
            }
        }

        /// <summary>
        /// Gets this chart anchor's zero-based order in the worksheet drawing layer.
        /// </summary>
        public int DrawingOrder => GetDrawingOrder();

        internal bool HasAbsoluteAnchor => FrameNode.Ancestor(Xdr, "absoluteAnchor").Exists;

        private bool IsGrouped => _chartSheet == null && FrameNode.Ancestor(Xdr, "grpSp").Exists;

        internal bool IsHiddenInGroup => IsGrouped && ExcelWorksheetDrawingObjectResolver.IsHiddenInGroup(FrameNode);

        /// <summary>The chart's place among the members of its outermost group, counted from one, or zero for a chart that is not in a group.</summary>
        internal int GroupMember => IsGrouped ? ExcelWorksheetDrawingObjectResolver.GetGroupMember(FrameNode) : 0;

        private bool TryGetGroupedPlace(ExcelWorksheetGeometryIndex? geometry, bool leavesOutHidden, bool defaultRowsHidden, out ExcelGroupedFramePlace place) =>
            ExcelWorksheetDrawingObjectResolver.TryPlaceGroupedFrame(FrameNode, DrawingsPartRef,
                geometry ?? ExcelPartRef.CreateGeometryIndex(DrawingsPartRef.ParentWorksheet), leavesOutHidden, defaultRowsHidden, out place);

        internal bool TryGetAbsoluteAnchorBounds(out int xPixels, out int yPixels, out int widthPixels, out int heightPixels) {
            xPixels = 0;
            yPixels = 0;
            widthPixels = 0;
            heightPixels = 0;
            OfficeXmlNode absoluteAnchor = FrameNode.Ancestor(Xdr, "absoluteAnchor");
            if (absoluteAnchor.IsNone) {
                return false;
            }
            if (IsGrouped) {
                if (!TryGetGroupedPlace(null, false, false, out ExcelGroupedFramePlace place) || place.Absolute is not { } corner) return false;
                (xPixels, yPixels, widthPixels, heightPixels) = (corner.X, corner.Y, Math.Max(1, place.Width), Math.Max(1, place.Height));
                return true;
            }

            OfficeXmlNode position = absoluteAnchor.Child(Xdr, "pos");
            OfficeXmlNode extent = absoluteAnchor.Child(Xdr, "ext");
            xPixels = ExcelImageExportLimits.ClampAbsoluteOffsetPixels(EmuOffsetToPixels(position.Int64Attribute("x") ?? 0L));
            yPixels = ExcelImageExportLimits.ClampAbsoluteOffsetPixels(EmuOffsetToPixels(position.Int64Attribute("y") ?? 0L));
            (int fallbackWidthPixels, int fallbackHeightPixels) = GetAnchorSizePixels();
            widthPixels = ExcelImageExportLimits.ClampExtentPixels(EmuToPixels(extent.Int64Attribute("cx"), fallbackWidthPixels));
            heightPixels = ExcelImageExportLimits.ClampExtentPixels(EmuToPixels(extent.Int64Attribute("cy"), fallbackHeightPixels));
            return widthPixels > 0 && heightPixels > 0;
        }

        /// <summary>
        /// Gets the detected chart type.
        /// </summary>
        public OfficeChartType ChartType {
            get {
                if (_chartEx != null) return _chartEx.ChartType
                    ?? throw new NotSupportedException("This Excel 2016 chart uses a layout, such as a region map, that has no OfficeChartType.");
                OfficeXmlNode plotArea = ChartNode().Child(C, "plotArea");
                return plotArea.IsNone ? OfficeChartType.ColumnClustered : ExcelChartUtils.InferChartType(plotArea);
            }
        }

        /// <summary>
        /// Gets the chart title text when present.
        /// </summary>
        public string? Title => _chartEx != null ? _chartEx.Title : GetChartTitleText(ChartNode());

        // Reads the chart data from the chart's source range; TryGetOfficeSnapshot is the public read.
        internal bool TryGetChartData(out OfficeChartData data) {
            if (_chartEx == null && TryReadData(out ExcelChartData source, out _)) {
                data = source.ToShared(ChartType);
                return true;
            }
            data = null!;
            return false;
        }

        /// <summary>Reads the chart data and reports why a strict projection rejected the chart while reading it.</summary>
        private bool TryReadData(out ExcelChartData data, out string? unsupportedReason, SourceFormatReader? cells = null) {
            unsupportedReason = null;
            try {
                ExcelPartRef chartPart = ChartPartRef();
                bool pivot = ExcelChartUtils.UsesPivotPoints(chartPart);
                ExcelChartDataRange? range = pivot ? null : _dataRange ?? ExcelChartUtils.TryExtractDataRange(chartPart, maximumPoints: _maximumDataPoints);
                ExcelSheet sheet = DataContextSheet(range);
                ExcelChartData? chartData = range == null
                    ? ExcelChartUtils.TryReadChartData(chartPart, sheet, _maximumDataPoints)
                    : ExcelChartUtils.ApplySeriesNames(chartPart, ExcelChartUtils.TryReadChartData(sheet, range, keepBlankCells: true, _maximumDataPoints), sheet);
                if (chartData == null) {
                    data = null!;
                    return false;
                }

                chartData = ExcelChartUtils.ApplyChartSeriesTypes(chartPart, chartData, ChartType);
                chartData = ExcelChartUtils.ApplyScatterSeriesXValues(chartPart, chartData, sheet, _maximumDataPoints);
                bool[]? hiddenSeries = null;
                // Custom error amounts lose the same hidden cells as the values, whenever the values lost any.
                ExcelSheet? selectVisibleAmountsFrom = null;
                if (OfficeOpenXmlChartSourceVisibility.PlotsVisibleCellsOnly(chartPart.Root.Child(C, "chart"))) {
                    ExcelChartData? allPoints = chartData;
                    chartData = ExcelChartUtils.SelectVisiblePoints(chartPart, sheet, chartData, pivot, modern: _waterfall != null, out hiddenSeries);
                    if (chartData == null) {
                        data = null!;
                        return false;
                    }
                    if (!ReferenceEquals(chartData, allPoints)) selectVisibleAmountsFrom = sheet;
                    if (cells != null && selectVisibleAmountsFrom != null) cells.VisibleOffsets = ExcelChartUtils.CreateVisibleOffsetReader(sheet);
                }
                chartData = ExcelChartUtils.PairBubbles(chartData);
                chartData = ApplyImageExportSeriesStyles(chartPart, chartData, ExcelPartRef.Workbook(_document),
                    selectVisibleAmountsFrom == null ? null : ExcelChartUtils.CreateVisibleNodeAmountSelector(selectVisibleAmountsFrom),
                    cells?.Cells, cells == null ? null : cells.FindVisible);
                if (cells != null && hiddenSeries?.Length == chartData.Series.Count) {
                    cells.HiddenSeries = hiddenSeries;
                    cells.HiddenColumns = hiddenSeries.Where((_, index) => chartData.Series[index].ChartType != OfficeChartType.Line).ToArray();
                }
                chartData = ExcelChartUtils.RemoveSeries(chartData, hiddenSeries);
                // With every series hidden Excel plots nothing, which no snapshot can stand for.
                if (chartData.Series.Count == 0) {
                    data = null!;
                    return false;
                }
                if (range != null) {
                    _dataRange = range;
                }
                data = chartData;
                return true;
            } catch (Exception exception) {
                if (exception is NotSupportedException) unsupportedReason = exception.Message;
                data = null!;
                return false;
            }
        }

        // A rendering snapshot with anchor geometry, for the PDF, HTML and other converters in this repository.
        internal bool TryGetSnapshot(out ExcelChartInfo snapshot) =>
            TryGetSnapshotCore(null, out snapshot, out _);

        internal bool TryGetSnapshot(ExcelWorksheetGeometryIndex geometry, out ExcelChartInfo snapshot) =>
            TryGetSnapshotCore(geometry, OfficeChartFidelity.Strict, out snapshot, out _);

        /// <summary>Creates a rendering snapshot at the requested chart fidelity.</summary>
        internal bool TryGetSnapshot(OfficeChartFidelity fidelity, out ExcelChartInfo snapshot) =>
            TryGetSnapshotCore(null, fidelity, out snapshot, out _);

        /// <summary>Creates a worksheet rendering snapshot at the requested chart fidelity.</summary>
        internal bool TryGetSnapshot(ExcelWorksheetGeometryIndex geometry, OfficeChartFidelity fidelity, out ExcelChartInfo snapshot) =>
            TryGetSnapshotCore(geometry, fidelity, out snapshot, out _);

        /// <summary>Reads the snapshot at the requested chart fidelity and reports why a chart whose data resolved cannot be projected.</summary>
        internal bool TryGetSnapshot(OfficeChartFidelity fidelity, out ExcelChartInfo snapshot, out string? unsupportedReason) =>
            TryGetSnapshotCore(null, fidelity, out snapshot, out unsupportedReason);

        private bool TryGetSnapshotCore(ExcelWorksheetGeometryIndex? geometry, out ExcelChartInfo snapshot, out string? unsupportedReason) =>
            TryGetSnapshotCore(geometry, OfficeChartFidelity.Strict, out snapshot, out unsupportedReason);

        private bool TryGetSnapshotCore(ExcelWorksheetGeometryIndex? geometry, OfficeChartFidelity fidelity, out ExcelChartInfo snapshot,
            out string? unsupportedReason) {
            unsupportedReason = null;
            if (_chartEx != null) {
                if (IsDrawn) return new ExcelChart(this, _chartEx).TryGetSnapshotCore(geometry, fidelity, out snapshot, out unsupportedReason);
                snapshot = null!;
                unsupportedReason = "Excel 2016 charts are not drawn by the shared chart renderer.";
                return false;
            }
            // On its own a chart has no place that could be wrong.
            if (geometry != null && HasBrokenAnchor()) {
                snapshot = null!;
                unsupportedReason = ExcelDrawingAnchorGeometry.BrokenAnchorReason;
                return false;
            }
            using var scope = OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartFidelityScope.Enter(fidelity);
            var cells = new SourceFormatReader(this);
            if (!TryReadData(out ExcelChartData data, out unsupportedReason, cells)) {
                snapshot = null!;
                return false;
            }

            try {
                (OfficeLength anchorWidth, OfficeLength anchorHeight) = GetAnchorSize(geometry);
                OfficeXmlNode plot = ChartSpaceNode().Child(C, "chart").Child(C, "plotArea");
                OfficeOpenXmlChartSecondaryAxis.QualifyLinearProjection(plot);
                var bubble = ReadBubbleImageSettings(plot);
                ChartLabels? labels = ReadChartLabels(plot, cells);
                OfficeChartStyle? style = CreateImageExportStyle(data.Categories.Count, labels);
                OfficeChartLayout? layout = CreateImageExportLayout(cells, labels);
                if (cells.HiddenColumns is { } hidden && layout?.PlotDetails is { Calculation: { } calculation } details)
                    layout = layout with { PlotDetails = details with { Calculation = calculation.WithoutSeries(hidden) } };
                IReadOnlyList<OfficeDiagnostic> diagnostics = CreateImageExportDiagnostics(cells).Concat(bubble.Diagnostics)
                    .Concat(scope.Approximations.Select(approximation => OfficeImageExportDiagnostics.Create(
                        OfficeDiagnosticSeverity.Warning, OfficeDiagnosticCodes.ChartApproximation, approximation,
                        GetImageExportSource(), OfficeConversionLossKind.Approximation))).ToArray();
                snapshot = new ExcelChartInfo(
                    Name,
                    Title ?? OfficeOpenXmlChartPlotSemantics.ReadAutomaticTitle(ChartNode(),
                        data.Series.Count == 1 ? data.Series[0].Name : null),
                    ChartType,
                    data,
                    GetAnchorRow(),
                    GetAnchorColumn(),
                    GetAnchorOffset(horizontal: true),
                    GetAnchorOffset(horizontal: false),
                    anchorWidth,
                    anchorHeight,
                    style,
                    layout,
                    diagnostics,
                    RadialLayout, bubble.Scale, bubble.Mode, bubble.ShowNegative);
                if (IsGrouped) {
                    if (!TryGetGroupedPlace(geometry, false, false, out ExcelGroupedFramePlace place)) {
                        snapshot = null!;
                        unsupportedReason = "The group places the chart outside the coordinate range.";
                        return false;
                    }
                    snapshot = snapshot.At(place);
                }
                return true;
            } catch (Exception exception) when (exception is ArgumentException || exception is FormatException ||
                exception is OverflowException || exception is NotSupportedException) {
                snapshot = null!;
                unsupportedReason = exception is NotSupportedException ? exception.Message : exception.GetType().Name + ": " + exception.Message;
                return false;
            }
        }

        /// <summary>
        /// Gets whether the chart declares a pivot table source.
        /// </summary>
        public bool IsPivotChart => !string.IsNullOrWhiteSpace(PivotTableName);

        /// <summary>
        /// Gets the pivot table name used as this chart's pivot source, if present.
        /// </summary>
        public string? PivotTableName {
            get {
                // Excel stores [Book.xlsx]Sheet!Table. Neither a sheet name nor the prefix is part of the table name.
                string? source = ChartPartRef().Root.Child(C, "pivotSource").ChildText(C, "name");
                int sheetEnd = source != null && source.StartsWith("[", StringComparison.Ordinal) ? source.LastIndexOf('!') : -1;
                return sheetEnd < 0 ? source : source!.Substring(sheetEnd + 1);
            }
        }

        /// <summary>
        /// Marks the chart as sourced from a pivot table.
        /// </summary>
        /// <param name="pivotTableName">Pivot table name to assign as the chart's pivot source.</param>
        /// <param name="formatId">Pivot chart format id.</param>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetPivotSource(string pivotTableName, uint formatId = 0U) {
            if (string.IsNullOrWhiteSpace(pivotTableName)) {
                throw new ArgumentNullException(nameof(pivotTableName));
            }

            OfficeXmlNode chartSpace = ChartPartRef().Root;
            if (chartSpace.IsNone) throw new InvalidOperationException("Chart space not found in chart part.");
            chartSpace.RemoveChildren(C, "pivotSource");

            OfficeXmlNode pivotSource = chartSpace.New(C, "pivotSource");
            pivotSource.With(
                pivotSource.NewText(C, "name", pivotTableName.Trim()),
                pivotSource.NewVal(C, "fmtId", formatId));

            OfficeXmlNode chart = chartSpace.Child(C, "chart");
            if (chart.Exists) {
                chartSpace.InsertBefore(pivotSource, chart);
            } else {
                chartSpace.Append(pivotSource);
            }
            ShowPivotFieldButtons(chartSpace);

            Save();
            return this;
        }

        // Excel shows the field buttons of a pivot chart only when the chart asks for them, and writes this for a new one.
        private static void ShowPivotFieldButtons(OfficeXmlNode chartSpace) {
            const string office2010Chart = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
            OfficeXmlNode extensions = chartSpace.Child(C, "extLst");
            if (extensions.IsNone) extensions = chartSpace.Append(chartSpace.New(C, "extLst"));
            foreach (OfficeXmlNode candidate in extensions.Children(C, "ext")) {
                if (string.Equals(candidate.Attribute("uri"), ExcelExtensionUris.PivotChartOptions, StringComparison.OrdinalIgnoreCase)) return;
            }
            OfficeXmlNode extension = extensions.Append(extensions.New(C, "ext"));
            extension.SetAttribute("uri", ExcelExtensionUris.PivotChartOptions);
            OfficeXmlNode options = extension.Append(extension.CreateElement(office2010Chart, "pivotOptions", "c14"));
            foreach (string button in new[] { "dropZoneFilter", "dropZoneCategories", "dropZoneData", "dropZoneSeries", "dropZonesVisible" })
                options.Append(options.CreateElement(office2010Chart, button, "c14")).SetAttribute("val", "1");
        }

        /// <summary>
        /// Updates the chart data (series and categories).
        /// </summary>
        /// <param name="data">The new values. A series without its own chart type keeps the type it has in the chart.</param>
        /// <param name="dataRange">The cells the chart refers to, or null for the chart's current cells. It needs a sheet, start cell and size.</param>
        /// <param name="writeToSheet">Whether the values are also written to those cells.</param>
        /// <exception cref="NotSupportedException">A classic chart cannot mark totals, and an Excel 2016 chart keeps its data on its own sheet.</exception>
        public ExcelChart UpdateData(OfficeChartData data, ExcelChartDataRange? dataRange = null, bool writeToSheet = true) {
            ArgumentNullException.ThrowIfNull(data);
            dataRange?.RequireCells(nameof(dataRange));
            if (_chartEx != null) {
                if (dataRange != null || !writeToSheet)
                    throw new NotSupportedException("An Excel 2016 chart keeps its data on the workbook's chart data sheet; pass only the data.");
                _chartEx.UpdateData(data);
                return this;
            }
            if (data.Series.Any(series => series.Totals is { Count: > 0 }))
                throw new NotSupportedException("A classic chart has no columns marked as totals. Leave out Totals, or create an Excel 2016 waterfall chart.");
            return UpdateData(DataContextSheet(null).ToExcelChartData(data, ChartType, keepChartType: true), dataRange, writeToSheet);
        }

        private ExcelChart UpdateData(ExcelChartData data, ExcelChartDataRange? dataRange, bool writeToSheet) {

            ExcelPartRef chartPart = ChartPartRef();
            ExcelChartDataRange? resolved = dataRange ?? _dataRange
                ?? ExcelChartUtils.TryExtractDataRange(chartPart, chartDataSheet: _document.GetOwnedChartDataSheetName());
            if (resolved == null) {
                throw new InvalidOperationException("Chart data range could not be resolved. Provide a data range explicitly.");
            }

            resolved = resolved.WithSize(data.Categories.Count, data.Series.Count);

            if (writeToSheet) {
                var targetSheet = _document[resolved.SheetName];
                bool numericCategories = ExcelChartUtils.NeedsNumericCategories(chartPart.Root.Child(C, "chart").Child(C, "plotArea"), data);
                targetSheet.WriteChartData(data, resolved.StartRow, resolved.StartColumn, includeHeaderRow: resolved.HasHeaderRow, numericCategories: numericCategories, orientation: resolved.Orientation);
            }

            HashSet<string> formatted = ExcelChartStyleWriter.SeriesIndexes(chartPart, out HashSet<string> varied);
            OfficeOpenXmlChartLegendEntries.Keep(ChartNode(), () => ExcelChartUtils.UpdateChartData(chartPart, data, resolved));
            ExcelChartStyleWriter.FormatAddedSeries(chartPart, formatted, varied);
            _dataRange = resolved;
            Save();
            return this;
        }

        /// <summary>
        /// Sets the chart title text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetTitle(string title) {
            ArgumentNullException.ThrowIfNull(title);
            if (_chartEx != null) {
                _chartEx.SetTitle(title);
                return this;
            }

            OfficeXmlNode chart = ChartNode();
            chart.SetOrdered(chart.NewVal(C, "autoTitleDeleted", false), CChartView.Order);

            OfficeXmlNode existingTitle = chart.Child(C, "title");
            OfficeXmlNode chartTitle = existingTitle.Exists ? existingTitle : chart.New(C, "title");
            OfficeOpenXmlChartThemeWriter.ReplaceTitleText(chartTitle, CreateChartText(chartTitle, title));
            if (chartTitle.Child(C, "layout").IsNone) {
                chartTitle.AddOrdered(chartTitle.New(C, "layout"), CTitleView.Order);
            }
            chartTitle.RemoveChildren(C, "overlay");
            chartTitle.AddOrdered(chartTitle.NewVal(C, "overlay", false), CTitleView.Order);

            if (existingTitle.IsNone) chart.InsertBefore(chartTitle, chart.FirstChild);
            if (!ExcelChartStyleWriter.Format(ChartPartRef(), chart.Child(C, "title")) && existingTitle.IsNone)
                OfficeOpenXmlChartThemeWriter.ApplyTitle(chart.Child(C, "title"), OfficeTheme.Default, fixedColors: true);

            Save();
            return this;
        }

        /// <summary>
        /// Sets the chart title text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetTitleTextStyle(OfficeLength? fontSize = null, bool? bold = null, bool? italic = null,
            OfficeColor? color = null, string? fontFamily = null) {
            ValidateTextStyle(fontSize, color, fontFamily);

            OfficeXmlNode chart = ChartNode();
            OfficeXmlNode title = chart.Child(C, "title");
            if (title.IsNone) {
                return this;
            }

            OfficeXmlNode chartText = title.Child(C, "tx");
            if (chartText.IsNone) {
                return this;
            }

            ApplyTextStyle(EnsureChartTextRunProperties(chartText), fontSize, bold, italic, color, fontFamily);
            Save();
            return this;
        }

        /// <summary>
        /// Removes the chart title.
        /// </summary>
        public ExcelChart ClearTitle() {
            if (_chartEx != null) {
                _chartEx.SetTitle(null);
                return this;
            }
            OfficeXmlNode chart = ChartNode();
            chart.RemoveChild(C, "title");
            chart.SetOrdered(chart.NewVal(C, "autoTitleDeleted", true), CChartView.Order);
            Save();
            return this;
        }

        /// <summary>
        /// Shows the legend and updates only the supplied position or overlay state.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetLegend(OfficeChartLegendPosition? position = null, bool? overlay = null) {
            OfficeXmlNode chart = ChartNode();
            OfficeXmlNode existingLegend = chart.Child(C, "legend");
            OfficeXmlNode legend = existingLegend.Exists ? existingLegend : chart.New(C, "legend");
            if (position.HasValue) {
                var entries = OfficeOpenXmlChartLegendEntries.Read(chart);
                string token = position.Value.ToOpenXmlToken();
                OfficeXmlNode legendPosition = legend.Child(C, "legendPos");
                if (legendPosition.Exists) legendPosition.SetVal(token);
                else legend.AddOrdered(legend.NewVal(C, "legendPos", token), CLegendView.Order);
                entries.Renumber(chart);
            }
            if (legend.Child(C, "layout").IsNone) {
                legend.AddOrdered(legend.New(C, "layout"), CLegendView.Order);
            }
            if (overlay.HasValue) {
                legend.RemoveChildren(C, "overlay");
                legend.AddOrdered(legend.NewVal(C, "overlay", overlay.Value), CLegendView.Order);
            } else if (legend.Child(C, "overlay").IsNone) {
                // Without it Excel draws the legend over the plot.
                legend.AddOrdered(legend.NewVal(C, "overlay", false), CLegendView.Order);
            }

            if (existingLegend.IsNone) {
                OfficeXmlNode plotArea = chart.Child(C, "plotArea");
                if (plotArea.Exists) {
                    plotArea.InsertAfterSelf(legend);
                } else {
                    chart.Append(legend);
                }
                ExcelChartStyleWriter.Format(ChartPartRef(), chart.Child(C, "legend"));
            }

            Save();
            return this;
        }

        /// <summary>
        /// Sets the legend text style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetLegendTextStyle(OfficeLength? fontSize = null, bool? bold = null, bool? italic = null,
            OfficeColor? color = null, string? fontFamily = null) {
            ValidateTextStyle(fontSize, color, fontFamily);

            OfficeXmlNode legend = ChartNode().Child(C, "legend");
            if (legend.IsNone) {
                return this;
            }

            ApplyTextStyle(EnsureTextPropertiesRunProperties(legend), fontSize, bold, italic, color, fontFamily);
            Save();
            return this;
        }

        /// <summary>
        /// Hides the chart legend.
        /// </summary>
        public ExcelChart HideLegend() {
            ChartNode().RemoveChild(C, "legend");
            Save();
            return this;
        }

        /// <summary>
        /// Applies a chart style/color preset; <see cref="ExcelChartStylePreset.Default"/> when none is given.
        /// </summary>
        /// <param name="preset">The style and color-style parts, or a built-in style id pair.</param>
        public ExcelChart ApplyStylePreset(ExcelChartStylePreset? preset = null) {
            preset ??= ExcelChartStylePreset.Default;
            _document.EnsureWorkbookThemeAndStyles();
            ExcelChartUtils.ApplyChartStyle(ChartPartRef(), preset);
            Save();
            return this;
        }

        private static string? GetChartTitleText(OfficeXmlNode chart) {
            OfficeXmlNode chartText = chart.Child(C, "title").Child(C, "tx");
            if (chartText.IsNone) {
                return null;
            }

            string text = string.Concat(chartText.Descendants(A, "t").Select(item => item.InnerText));
            return string.IsNullOrWhiteSpace(text) ? null : text.Trim();
        }

        /// <summary>The <c>xdr:from</c> marker of the frame's one-cell or two-cell anchor, or none.</summary>
        private OfficeXmlNode GetFromMarker() {
            OfficeXmlNode marker = FrameNode.Ancestor(Xdr, "oneCellAnchor").Child(Xdr, "from");
            return marker.Exists ? marker : FrameNode.Ancestor(Xdr, "twoCellAnchor").Child(Xdr, "from");
        }

        /// <summary>Moves the chart so its top-left corner is at a cell, keeping its size.</summary>
        /// <param name="cell">A1 reference of the cell, for example <c>G2</c>.</param>
        /// <param name="offsetX">Horizontal offset from the cell edge.</param>
        /// <param name="offsetY">Vertical offset from the cell edge.</param>
        /// <returns>The same chart.</returns>
        /// <exception cref="InvalidOperationException">The chart fills a chart sheet.</exception>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelChart SetAt(string cell, OfficeLength offsetX = default, OfficeLength offsetY = default) {
            (int row, int column) = ExcelDrawingAnchorGeometry.ParseTargetCell(cell);
            if (_chartSheet != null) throw new InvalidOperationException("The chart fills a chart sheet, which has no cells. Move it to a worksheet first.");
            if (_chartEx != null) {
                _chartEx.SetAt(cell, offsetX, offsetY);
                return this;
            }
            return Locking.ExecuteWrite(_document.EnsureLock(), () => {
                OfficeXmlNode marker = GetFromMarker();
                OfficeXmlNode anchor = marker.Exists ? marker.Parent : FrameNode.Ancestor(Xdr, "absoluteAnchor");
                ExcelDrawingAnchorGeometry.MoveTo(anchor, FrameNode.Child(Xdr, "xfrm"), DrawingsPartRef, row, column, offsetX, offsetY);
                SaveDrawing();
                return this;
            });
        }

        private int GetAnchorRow() => ParseOneBasedMarker(GetFromMarker().ChildText(Xdr, "row"), 1048576);

        private int GetAnchorColumn() => ParseOneBasedMarker(GetFromMarker().ChildText(Xdr, "col"), 16384);

        private OfficeLength GetAnchorOffset(bool horizontal) =>
            OfficeLength.Emus(ParseEmuOffset(GetFromMarker().ChildText(Xdr, horizontal ? "colOff" : "rowOff")));

        /// <summary>
        /// Moves a snapshot of this chart to the visible cells it covers. Returns false when the chart lies in hidden cells alone.
        /// </summary>
        internal bool TryPlaceInVisibleCells(ExcelWorksheetGeometryIndex geometry, bool defaultRowsHidden, ref ExcelChartInfo snapshot) {
            OfficeXmlNode marker = GetFromMarker();
            if (marker.IsNone) return true;
            if (IsGrouped) {
                if (!TryGetGroupedPlace(geometry, true, defaultRowsHidden, out ExcelGroupedFramePlace place) || place.IsHidden) return false;
                snapshot = snapshot.At(place);
                return true;
            }
            ExcelVisibleDrawingAnchor anchor = ExcelVisibleDrawingAnchor.Read(marker.Parent, FrameNode.Child(Xdr, "xfrm"), DrawingsPartRef,
                snapshot.Width, snapshot.Height, geometry, defaultRowsHidden);
            if (anchor.IsHidden) return false;
            if (anchor.IsAdjusted) snapshot = snapshot.At(anchor);
            return true;
        }

        /// <summary>Whether the chart, or the group around it, starts and ends in a cell.</summary>
        internal bool HasTwoCellAnchor => FrameNode.Ancestor(Xdr, "twoCellAnchor").Exists;

        /// <summary>The same chart over cells with the sizes of an output, which are known after the chart was read.</summary>
        internal ExcelChartInfo PlaceOver(ExcelWorksheetGeometryIndex cellSizes, bool leavesOutHidden, bool defaultRowsHidden, ExcelChartInfo snapshot) {
            if (IsGrouped) {
                return TryGetGroupedPlace(cellSizes, leavesOutHidden, defaultRowsHidden, out ExcelGroupedFramePlace place) && !place.IsHidden ? snapshot.At(place) : snapshot;
            }
            OfficeXmlNode marker = GetFromMarker();
            if (marker.IsNone) return snapshot;
            (OfficeLength width, OfficeLength height) = GetAnchorSize(cellSizes);
            ExcelVisibleDrawingAnchor anchor = ExcelVisibleDrawingAnchor.Read(marker.Parent, FrameNode.Child(Xdr, "xfrm"), DrawingsPartRef,
                width, height, leavesOutHidden ? cellSizes : null, defaultRowsHidden);
            return anchor.IsHidden ? snapshot : snapshot.At(anchor);
        }

        private bool HasBrokenAnchor() {
            // Groups and compatibility markup can stand between the frame and its anchor, which places the outermost group.
            OfficeXmlNode anchor = FrameNode.Parent, group = default;
            for (; anchor.Exists && !ExcelDrawingAnchorGeometry.IsAnchor(anchor); anchor = anchor.Parent) {
                if (anchor.Is(Xdr, "grpSp")) group = anchor;
            }
            return ExcelDrawingAnchorGeometry.IsBroken(anchor, group.Exists ? ExcelDrawingAnchorGeometry.TransformOf(group) : default, DrawingsPartRef);
        }

        private (OfficeLength Width, OfficeLength Height) GetAnchorSize(ExcelWorksheetGeometryIndex? geometry) {
            OfficeXmlNode twoCell = FrameNode.Ancestor(Xdr, "twoCellAnchor");
            if (twoCell.Child(Xdr, "from").Exists && twoCell.Child(Xdr, "to").Exists) {
                ExcelPartRef worksheet = DrawingsPartRef.ParentWorksheet;
                ExcelWorksheetGeometryIndex index = geometry ?? ExcelPartRef.CreateGeometryIndex(worksheet);
                return (GetTwoCellLength(twoCell, index, true), GetTwoCellLength(twoCell, index, false));
            }
            OfficeXmlNode extent = FrameNode.Ancestor(Xdr, "absoluteAnchor").Child(Xdr, "ext");
            if (extent.IsNone) extent = FrameNode.Ancestor(Xdr, "oneCellAnchor").Child(Xdr, "ext");
            return (extent.Int64Attribute("cx") is long cx && cx > 0 ? OfficeLength.Emus(cx) : OfficeLength.Pixels(480),
                extent.Int64Attribute("cy") is long cy && cy > 0 ? OfficeLength.Emus(cy) : OfficeLength.Pixels(320));
        }

        private static OfficeLength GetTwoCellLength(OfficeXmlNode anchor, ExcelWorksheetGeometryIndex geometry, bool horizontal) {
            OfficeXmlNode start = anchor.Child(Xdr, "from");
            OfficeXmlNode end = anchor.Child(Xdr, "to");
            if (start.IsNone || end.IsNone) return OfficeLength.Pixels(horizontal ? 480 : 320);
            int from = ParseZeroBasedMarker(start.ChildText(Xdr, horizontal ? "col" : "row"));
            int to = ParseZeroBasedMarker(end.ChildText(Xdr, horizontal ? "col" : "row"));
            if (!ExcelImageExportLimits.IsValidMarkerSpan(from, to, horizontal ? 16384 : 1048576)
                || !ExcelDrawingAnchorGeometry.HasReadableOffsets(anchor, horizontal ? "colOff" : "rowOff"))
                return OfficeLength.Pixels(horizontal ? 480 : 320);
            decimal emus = 0;
            for (int index = from; index < to; index++)
                emus += horizontal ? geometry.GetColumnLength(index + 1).ToEmus() : geometry.GetRowLength(index + 1).ToEmus();
            emus += (decimal)ParseEmuOffset(end.ChildText(Xdr, horizontal ? "colOff" : "rowOff"))
                - ParseEmuOffset(start.ChildText(Xdr, horizontal ? "colOff" : "rowOff"));
            return OfficeLength.Emus((long)Math.Max(1m, emus));
        }

        private (int WidthPixels, int HeightPixels) GetAnchorSizePixels(ExcelWorksheetGeometryIndex? geometry = null) {
            OfficeXmlNode twoCellAnchor = FrameNode.Ancestor(Xdr, "twoCellAnchor");
            if (twoCellAnchor.Child(Xdr, "from").Exists && twoCellAnchor.Child(Xdr, "to").Exists) {
                ExcelPartRef worksheetPart = DrawingsPartRef.ParentWorksheet;
                ExcelWorksheetGeometryIndex effectiveGeometry = geometry ?? ExcelPartRef.CreateGeometryIndex(worksheetPart);
                bool hasWidth = TryGetTwoCellAnchorSizePixels(twoCellAnchor, worksheetPart, effectiveGeometry, horizontal: true, out int widthPixels);
                bool hasHeight = TryGetTwoCellAnchorSizePixels(twoCellAnchor, worksheetPart, effectiveGeometry, horizontal: false, out int heightPixels);
                return (hasWidth ? widthPixels : 480, hasHeight ? heightPixels : 320);
            }

            OfficeXmlNode absoluteExtent = FrameNode.Ancestor(Xdr, "absoluteAnchor").Child(Xdr, "ext");
            if (absoluteExtent.Exists) {
                return (
                    EmuToPixels(absoluteExtent.Int64Attribute("cx"), 480),
                    EmuToPixels(absoluteExtent.Int64Attribute("cy"), 320));
            }

            OfficeXmlNode extent = FrameNode.Ancestor(Xdr, "oneCellAnchor").Child(Xdr, "ext");
            return (EmuToPixels(extent.Int64Attribute("cx"), 480), EmuToPixels(extent.Int64Attribute("cy"), 320));
        }

        private int GetDrawingOrder() {
            OfficeXmlNode anchor = FrameNode.Ancestor(Xdr, "oneCellAnchor");
            if (anchor.IsNone) anchor = FrameNode.Ancestor(Xdr, "twoCellAnchor");
            if (anchor.IsNone) anchor = FrameNode.Ancestor(Xdr, "absoluteAnchor");
            return ExcelDrawingMarkup.AnchorOrder(DrawingsPartRef.Root, anchor);
        }

        private static bool TryGetTwoCellAnchorSizePixels(OfficeXmlNode anchor, ExcelPartRef worksheetPart, ExcelWorksheetGeometryIndex geometry, bool horizontal, out int pixels) {
            pixels = 0;
            OfficeXmlNode fromMarker = anchor.Child(Xdr, "from");
            OfficeXmlNode toMarker = anchor.Child(Xdr, "to");
            if (fromMarker.IsNone || toMarker.IsNone) {
                return false;
            }

            int from = horizontal ? ParseZeroBasedMarker(fromMarker.ChildText(Xdr, "col")) : ParseZeroBasedMarker(fromMarker.ChildText(Xdr, "row"));
            int to = horizontal ? ParseZeroBasedMarker(toMarker.ChildText(Xdr, "col")) : ParseZeroBasedMarker(toMarker.ChildText(Xdr, "row"));
            int maximumMarker = horizontal ? 16384 : 1048576;
            if (!ExcelImageExportLimits.IsValidMarkerSpan(from, to, maximumMarker)) {
                return false;
            }

            long fromOffset = ParseEmuOffset(fromMarker.ChildText(Xdr, horizontal ? "colOff" : "rowOff"));
            long toOffset = ParseEmuOffset(toMarker.ChildText(Xdr, horizontal ? "colOff" : "rowOff"));
            double maximumDigitWidth = ExcelPartRef.GetMaximumDigitWidth(worksheetPart);
            long basePixels = 0L;
            for (int index = from; index < to; index++) {
                basePixels += horizontal
                    ? geometry.GetColumnWidthPixels(index + 1, maximumDigitWidth)
                    : geometry.GetRowHeightPixels(index + 1);
            }

            int offsetPixels = ExcelImageExportLimits.EmuOffsetDifferencePixels(fromOffset, toOffset);
            long totalPixels = Math.Max(1L, basePixels + offsetPixels);
            pixels = ExcelImageExportLimits.ClampExtentPixels((int)Math.Min(int.MaxValue, totalPixels));
            return pixels > 0;
        }

        private static int ParseOneBasedMarker(string? value, int maximum) {
            return int.TryParse(value, out int zeroBased) && zeroBased >= 0 && zeroBased < maximum ? zeroBased + 1 : 1;
        }

        private static int ParseZeroBasedMarker(string? value) {
            return int.TryParse(value, out int zeroBased) && zeroBased >= 0 ? zeroBased : 0;
        }

        private static long ParseEmuOffset(string? value) {
            return long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long emu) ? emu : 0L;
        }

        private static int EmuOffsetToPixels(long emu) {
            double pixels = Math.Round(emu / 9525D);
            if (pixels <= -int.MaxValue) return -int.MaxValue;
            if (pixels >= int.MaxValue) return int.MaxValue;
            return ExcelImageExportLimits.ClampOffsetPixels((int)pixels);
        }

        private static int EmuToPixels(long? emu, int fallback) {
            if (!emu.HasValue || emu.Value <= 0) {
                return fallback;
            }

            double pixels = Math.Round(emu.Value / 9525D);
            return ExcelImageExportLimits.ClampExtentPixels(pixels >= int.MaxValue ? int.MaxValue : Math.Max(1, (int)pixels));
        }

        /// <summary>
        /// Records a chart edit. The chart part keeps its loaded XML tree, and every package save writes that tree,
        /// so serializing it here as well would build the chart XML a second time for each edit.
        /// </summary>
        private void Save() => MarkChartDirty();

        /// <summary>
        /// Chart and drawing edits leave worksheet cells alone, so rows waiting for the direct worksheet writer stay there.
        /// </summary>
        private void MarkChartDirty() {
            using (_document.PreserveDirectDataSetFastSaveStateDuringDirtyMarks()) {
                _document.MarkPackageDirty();
            }
        }
    }
}
