using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Collections.Concurrent;
using System.Globalization;
using System.Xml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Automatically fits all columns based on their content.
        /// </summary>
        /// <param name="mode">Overrides how the auto-fit work is scheduled across columns.</param>
        /// <param name="ct">Cancels the auto-fit pass while widths are being measured or applied.</param>
        public void AutoFitColumns(ExcelExecutionMode? mode = null, CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            if (_excelDocument.TryEnableDirectTabularSaveCandidateAutoFit(this, ct)
                || TryAutoFitPendingCells(null, mode, ct)
                || TryAutoFitRecordedCells(null, mode, ct)) {
                return;
            }

            _excelDocument.MaterializeDeferredDataSetImport(ct);
            if (CanSkipStableAutoFitColumns(null, ct)) {
                ct.ThrowIfCancellationRequested();
                return;
            }

            var planWatch = EffectiveExecution.OnTiming == null ? null : System.Diagnostics.Stopwatch.StartNew();
            var measurementPlan = BuildAutoFitMeasurementPlanForAllColumns(ct);
            if (planWatch != null) {
                planWatch.Stop();
                EffectiveExecution.ReportTiming("AutoFitColumns.BuildPlan", planWatch.Elapsed);
            }
            ct.ThrowIfCancellationRequested();
            if (measurementPlan.Columns.Count == 0) return;
            AutoFitColumnsInternal(measurementPlan, mode, ct);
            RefreshTablePrintDefaults();
        }

        /// <summary>
        /// Automatically fits the supplied set of column indexes.
        /// </summary>
        /// <param name="columnIndexes">1-based column indexes that should be resized to fit their content.</param>
        /// <param name="mode">Overrides how the auto-fit work is scheduled across the selected columns.</param>
        /// <param name="ct">Cancels the auto-fit pass for the selected columns.</param>
        public void AutoFitColumnsFor(IEnumerable<int> columnIndexes, ExcelExecutionMode? mode = null, CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            if (columnIndexes == null) return;
            var list = columnIndexes.Where(i => i > 0).Distinct().OrderBy(i => i).ToList();
            ct.ThrowIfCancellationRequested();
            if (list.Count == 0) return;
            if (_excelDocument.TryEnableDirectTabularSaveCandidateAutoFit(this, list, ct)
                || TryAutoFitPendingCells(list, mode, ct)) {
                return;
            }

            _excelDocument.MaterializeDeferredDataSetImport(ct);
            if (CanSkipStableAutoFitColumns(list, ct)) {
                ct.ThrowIfCancellationRequested();
                return;
            }

            AutoFitColumnsInternal(list, mode, ct);
        }

        private void AutoFitContiguousColumns(int startColumn, int columnCount, ExcelExecutionMode? mode = null, CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            if (startColumn <= 0 || columnCount <= 0) return;
            if (startColumn == 1) {
                int[] directCandidateColumns = new int[columnCount];
                for (int i = 0; i < directCandidateColumns.Length; i++) {
                    directCandidateColumns[i] = i + 1;
                }

                if (_excelDocument.TryEnableDirectTabularSaveCandidateAutoFit(this, directCandidateColumns, ct)) {
                    return;
                }
            }

            _excelDocument.MaterializeDeferredDataSetImport(ct);

            var columns = new int[columnCount];
            for (int i = 0; i < columns.Length; i++) {
                columns[i] = startColumn + i;
            }

            if (CanSkipStableAutoFitColumns(columns, ct)) {
                ct.ThrowIfCancellationRequested();
                return;
            }

            AutoFitColumnsInternal(columns, mode, ct);
        }

        /// <summary>
        /// Automatically fits all columns except the supplied indexes.
        /// </summary>
        /// <param name="columnsToSkip">1-based column indexes that should not be resized.</param>
        /// <param name="mode">Overrides how the auto-fit work is scheduled for the remaining columns.</param>
        /// <param name="ct">Cancels the auto-fit pass before it completes.</param>
        public void AutoFitColumnsExcept(IEnumerable<int> columnsToSkip, ExcelExecutionMode? mode = null, CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            var skip = new HashSet<int>(columnsToSkip ?? Array.Empty<int>());
            ct.ThrowIfCancellationRequested();
            if (_excelDocument.TryGetDirectTabularSaveCandidateColumnCount(this, out int directColumnCount)) {
                var directRemaining = Enumerable.Range(1, directColumnCount).Where(i => !skip.Contains(i)).ToList();
                ct.ThrowIfCancellationRequested();
                if (directRemaining.Count == 0 || _excelDocument.TryEnableDirectTabularSaveCandidateAutoFit(this, directRemaining, ct)) {
                    return;
                }
            }

            _excelDocument.MaterializeDeferredDataSetImport(ct);
            var remaining = GetAllColumnIndices().Where(i => i > 0 && !skip.Contains(i)).OrderBy(i => i).ToList();
            ct.ThrowIfCancellationRequested();
            if (remaining.Count == 0) return;
            if (CanSkipStableAutoFitColumns(remaining, ct)) {
                ct.ThrowIfCancellationRequested();
                return;
            }

            AutoFitColumnsInternal(remaining, mode, ct);
        }


        private void AutoFitColumnsInternal(IReadOnlyList<int> columnsList, ExcelExecutionMode? mode, CancellationToken ct) {
            ct.ThrowIfCancellationRequested();
            if (columnsList.Count == 0) return;
            var planWatch = EffectiveExecution.OnTiming == null ? null : System.Diagnostics.Stopwatch.StartNew();
            var measurementPlan = BuildAutoFitMeasurementPlan(columnsList, ct);
            if (planWatch != null) {
                planWatch.Stop();
                EffectiveExecution.ReportTiming("AutoFitColumns.BuildPlan", planWatch.Elapsed);
            }
            AutoFitColumnsInternal(measurementPlan, mode, ct);
        }

        private void AutoFitColumnsInternal(AutoFitMeasurementPlan measurementPlan, ExcelExecutionMode? mode, CancellationToken ct) {
            ct.ThrowIfCancellationRequested();
            var columnsList = measurementPlan.Columns;
            if (columnsList.Count == 0) return;
            double[] computed = new double[columnsList.Count];
            int workload = Math.Max(columnsList.Count, measurementPlan.Measurements.Count);

            ExecuteWithPolicy(
                opName: "AutoFitColumns",
                itemCount: workload,
                overrideMode: mode,
                sequentialCore: () => {
                    var sheetData = GetOrCreateSheetData();
                    if (sheetData == null) return;

                    var calculateWatch = EffectiveExecution.OnTiming == null ? null : System.Diagnostics.Stopwatch.StartNew();
                    computed = CalculateColumnWidths(measurementPlan, ct, parallel: false);
                    if (calculateWatch != null) {
                        calculateWatch.Stop();
                        EffectiveExecution.ReportTiming("AutoFitColumns.CalculateWidths", calculateWatch.Elapsed);
                    }

                    ct.ThrowIfCancellationRequested();
                    var applyWatch = EffectiveExecution.OnTiming == null ? null : System.Diagnostics.Stopwatch.StartNew();
                    SetColumnWidthsCore(columnsList, computed);

                    if (EffectiveExecution.SaveWorksheetAfterAutoFit) {
                        SaveWorksheetMetadata();
                    }
                    MarkRequiresSavePreparation();
                    _hasWorksheetMutations = false;
                    if (applyWatch != null) {
                        applyWatch.Stop();
                        EffectiveExecution.ReportTiming("AutoFitColumns.ApplyWidths", applyWatch.Elapsed);
                    }
                },
                computeParallel: () => {
                    var calculateWatch = EffectiveExecution.OnTiming == null ? null : System.Diagnostics.Stopwatch.StartNew();
                    computed = CalculateColumnWidths(measurementPlan, ct, parallel: true);
                    if (calculateWatch != null) {
                        calculateWatch.Stop();
                        EffectiveExecution.ReportTiming("AutoFitColumns.CalculateWidths", calculateWatch.Elapsed);
                    }
                },
                applySequential: () => {
                    ct.ThrowIfCancellationRequested();
                    var applyWatch = EffectiveExecution.OnTiming == null ? null : System.Diagnostics.Stopwatch.StartNew();
                    SetColumnWidthsCore(columnsList, computed);
                    if (EffectiveExecution.SaveWorksheetAfterAutoFit) {
                        SaveWorksheetMetadata();
                    }
                    MarkRequiresSavePreparation();
                    _hasWorksheetMutations = false;
                    if (applyWatch != null) {
                        applyWatch.Stop();
                        EffectiveExecution.ReportTiming("AutoFitColumns.ApplyWidths", applyWatch.Elapsed);
                    }
                },
                ct: ct
            );
        }

        private HashSet<int> GetAllColumnIndices() {
            using Locking.ReadScope read = EnterCellReadLock();
            ExcelWorksheetGrid? sheetData = GetOrCreateSheetData();
            if (sheetData == null) return new HashSet<int>();

            HashSet<int> columnIndexes = new HashSet<int>();

            foreach (ExcelWorksheetScan.CellValueView cell in ExcelWorksheetScan.ReadCells(sheetData)) {
                if (cell.Column > 0) columnIndexes.Add(cell.Column);
            }

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode column in WorksheetMetadataRoot.Child(spreadsheet, "cols").Children(spreadsheet, "col")) {
                uint min = ReadLayoutUInt32(column, "min") ?? 0U;
                uint max = Math.Min(ReadLayoutUInt32(column, "max") ?? 0U, ExcelA1.MaxColumns);
                for (uint index = min; index <= max; index++) columnIndexes.Add((int)index);
            }

            return columnIndexes;
        }


        private double[] CalculateColumnWidths(IReadOnlyList<int> columnsList, CancellationToken ct) {
            var plan = BuildAutoFitMeasurementPlan(columnsList, ct);
            return CalculateColumnWidths(plan, ct, parallel: false);
        }

        private double[] CalculateColumnWidths(AutoFitMeasurementPlan plan, CancellationToken ct, bool parallel) {
            double[] widths = new double[plan.Columns.Count];
            if (plan.Measurements.Count == 0 || plan.Columns.Count == 0) {
                return widths;
            }

            var catalog = AutoFitStyleCatalog.Read(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(_excelDocument)));
            var defaultFont = GetWorkbookDefaultFontInfo();
            var measurer = new AutoFitWidthMeasurer(catalog, defaultFont);

            static void ApplyMeasurement(AutoFitMeasurement measurement, double[] localWidths, AutoFitWidthMeasurer localMeasurer) {
                double width = localMeasurer.Measure(measurement.Text, measurement.StyleIndex, measurement.RichTextRuns);
                if (width > localWidths[measurement.TargetIndex]) localWidths[measurement.TargetIndex] = width;
            }

            // Table and AutoFilter header cells are painted bold by the table style and
            // carry a filter button, neither of which their cell format records.
            void ApplyHeaderMeasurements() {
                EnsureAutoFitSharedStringPart();
                using Locking.ReadScope read = EnterCellReadLock();
                var textContext = CreateAutoFitTextContext();
                foreach (AutoFitHeaderCell header in GetAutoFitHeaderCells(plan.Columns)) {
                    ct.ThrowIfCancellationRequested();
                    ExcelGridRow? row = TryGetRowElement(header.Row, header.Column);
                    ExcelGridCell? cell = FindSnapshotCell(row, header.Row, header.Column, out ExcelStoredCell? compact);
                    if (cell == null && !compact.HasValue) continue;
                    uint styleIndex = cell != null ? GetCellDisplayStyleIndex(cell)
                        : ResolveDisplayStyleIndex(compact!.Value.HasStyle ? compact.Value.Style : null, row, header.Column);
                    string text = cell != null ? GetCellAutoFitText(cell, textContext)
                        : GetCompactAutoFitText(compact!.Value, styleIndex, textContext);
                    if (string.IsNullOrWhiteSpace(text)) continue;
                    double columnWidth = measurer.MeasureHeader(text, styleIndex, header.Bold, header.FilterButton);
                    if (columnWidth > widths[header.TargetIndex]) widths[header.TargetIndex] = columnWidth;
                }
            }

            if (!parallel || plan.Measurements.Count < 2) {
                for (int i = 0; i < plan.Measurements.Count; i++) {
                    ct.ThrowIfCancellationRequested();
                    ApplyMeasurement(plan.Measurements[i], widths, measurer);
                }

                ApplyHeaderMeasurements();
                return widths;
            }

            object mergeLock = new object();
            var options = new ParallelOptions {
                CancellationToken = ct,
                MaxDegreeOfParallelism = EffectiveExecution.MaxDegreeOfParallelism ?? -1
            };

            Parallel.ForEach(Partitioner.Create(0, plan.Measurements.Count), options,
                () => new AutoFitParallelState(plan.Columns.Count, new AutoFitWidthMeasurer(catalog, defaultFont)),
                (range, _, localState) => {
                    for (int i = range.Item1; i < range.Item2; i++) {
                        ct.ThrowIfCancellationRequested();
                        ApplyMeasurement(plan.Measurements[i], localState.Widths, localState.Measurer);
                    }

                    return localState;
                },
                localState => {
                    lock (mergeLock) {
                        for (int i = 0; i < widths.Length; i++) {
                            if (localState.Widths[i] > widths[i]) {
                                widths[i] = localState.Widths[i];
                            }
                        }
                    }
                });

            ApplyHeaderMeasurements();
            return widths;
        }


        /// <summary>Width Excel reserves for the AutoFilter drop-down button, in 96 DPI pixels.</summary>
        private const double AutoFitFilterButtonPixels = 17D;

        private readonly struct AutoFitHeaderCell {
            internal AutoFitHeaderCell(int row, int column, int targetIndex, bool bold, bool filterButton) {
                Row = row;
                Column = column;
                TargetIndex = targetIndex;
                Bold = bold;
                FilterButton = filterButton;
            }

            internal int Row { get; }
            internal int Column { get; }
            internal int TargetIndex { get; }
            internal bool Bold { get; }
            internal bool FilterButton { get; }
        }

        private List<AutoFitHeaderCell> GetAutoFitHeaderCells(IReadOnlyList<int> columns) {
            var targets = new Dictionary<int, int>(columns.Count);
            for (int index = 0; index < columns.Count; index++) targets[columns[index]] = index;
            var headers = new Dictionary<(int Row, int Column), AutoFitHeaderCell>();
            void Add(string? reference, bool bold, bool filterButton) {
                if (!ExcelA1.TryParseRange(reference ?? string.Empty, out int firstRow, out int firstColumn, out _, out int lastColumn)) return;
                for (int column = firstColumn; column <= lastColumn; column++) {
                    if (!targets.TryGetValue(column, out int target)) continue;
                    if (headers.TryGetValue((firstRow, column), out AutoFitHeaderCell existing)) {
                        bold |= existing.Bold;
                        filterButton |= existing.FilterButton;
                    }

                    headers[(firstRow, column)] = new AutoFitHeaderCell(firstRow, column, target, bold, filterButton);
                }
            }

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = part.Root;
                if (table.IsNone || (ReadLayoutUInt32(table, "headerRowCount") ?? 1U) == 0U) continue;
                Add(table.Attribute("ref"), bold: true, filterButton: table.Child(spreadsheet, "autoFilter").Exists);
            }

            OfficeXmlNode sheetFilter = WorksheetMetadataRoot.Child(spreadsheet, "autoFilter");
            if (sheetFilter.Exists) Add(sheetFilter.Attribute("ref"), bold: false, filterButton: true);
            return headers.Values.ToList();
        }

        internal void ApplyAutoFitColumnWidthsForDeferredMaterialization(double[] widths) {
            if (widths == null || widths.Length == 0) {
                return;
            }

            int[] columnIndexes = new int[widths.Length];
            for (int i = 0; i < columnIndexes.Length; i++) {
                columnIndexes[i] = i + 1;
            }

            SetColumnWidthsCore(columnIndexes, widths);
            MarkRequiresSavePreparation();
            _hasWorksheetMutations = false;
        }


        /// <summary>
        /// Auto-fits the width of the specified column based on its contents.
        /// </summary>
        /// <param name="columnIndex">1-based column index.</param>
        public void AutoFitColumn(int columnIndex) {
            if (columnIndex <= 0) {
                return;
            }

            if (_excelDocument.TryEnableDirectTabularSaveCandidateAutoFit(this, [columnIndex])
                || TryAutoFitPendingCells([columnIndex], null, CancellationToken.None)
                || TryAutoFitRecordedCells([columnIndex], null, CancellationToken.None)) {
                return;
            }

            _excelDocument.MaterializeDeferredDataSetImport();
            if (CanSkipStableAutoFitColumns([columnIndex], CancellationToken.None)) {
                return;
            }

            WriteLockConditional(() => {
                var width = CalculateColumnWidths([columnIndex], CancellationToken.None)[0];
                SetColumnWidthCore(columnIndex, width);
                if (EffectiveExecution.SaveWorksheetAfterAutoFit) {
                    SaveWorksheetMetadata();
                }
            });
        }
    }
}
