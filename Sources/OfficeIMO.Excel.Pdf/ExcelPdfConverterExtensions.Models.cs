using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>The cells that repeated print titles may still add to one sheet, shared by all its print areas.</summary>
        private sealed class RepeatedTitleAllowance {
            private readonly ExcelPdfExportOptions _options;
            private long _remaining = 1_000_000L;

            public RepeatedTitleAllowance(ExcelPdfExportOptions options) => _options = options;

            public long GetMaxProjectedCells(WorksheetPdfExportPlan plan, int columns) =>
                _options.GetMaxProjectedCells((long)plan.ExportedRows * columns, plan.ExportData.Values.LongLength, _remaining);

            public void Use(WorksheetPdfExportPlan plan, int columns, long projectedCells) =>
                _remaining = Math.Max(0L, _remaining - Math.Max(0L, projectedCells - (long)plan.ExportedRows * columns));
        }

        private sealed class WorksheetPdfExportPlan {
            public WorksheetPdfExportPlan(string sheetName, ExcelSheetPageSetup? pageSetup, ExcelSheet.ExcelHeaderFooterInfo? headerFooter, SheetExportData exportData, IReadOnlyList<WorksheetImageExportData> images, IReadOnlyList<WorksheetChartExportData> charts, bool hasTable, int exportedRows, IReadOnlyList<int> manualRowBreaks, IReadOnlyList<int> manualColumnBreaks, string bookmarkName, WorksheetGeometryData geometry, bool clipToExportRange) {
                SheetName = sheetName;
                PageSetup = pageSetup;
                HeaderFooter = headerFooter;
                ExportData = exportData;
                Images = images;
                Charts = charts;
                HasTable = hasTable;
                ExportedRows = exportedRows;
                ManualRowBreaks = manualRowBreaks;
                ManualColumnBreaks = manualColumnBreaks;
                BookmarkName = bookmarkName;
                Geometry = geometry;
                ClipToExportRange = clipToExportRange;
            }

            public string SheetName { get; }
            public ExcelSheetPageSetup? PageSetup { get; }
            public ExcelSheet.ExcelHeaderFooterInfo? HeaderFooter { get; }
            public SheetExportData ExportData { get; }
            public IReadOnlyList<WorksheetImageExportData> Images { get; }
            public IReadOnlyList<WorksheetChartExportData> Charts { get; }
            public ExcelSheetPrintOptions? PrintOptions { get; set; }
            public IReadOnlyList<OfficeIMO.Excel.Utilities.ExcelWorksheetDrawingObjectInfo> DrawingObjects { get; set; } = Array.Empty<OfficeIMO.Excel.Utilities.ExcelWorksheetDrawingObjectInfo>();
            public bool HasTable { get; }
            public int ExportedRows { get; }
            public IReadOnlyList<int> ManualRowBreaks { get; }
            public IReadOnlyList<int> ManualColumnBreaks { get; }
            public string BookmarkName { get; }
            public WorksheetGeometryData Geometry { get; }
            public bool ClipToExportRange { get; }
            public bool RightToLeft { get; set; }
            public bool LeavesOutBlankPages { get; set; }
            /// <summary>The worksheet, or null when it was read within limits.</summary>
            public ExcelSheet? Sheet { get; set; }
            /// <summary>The calculated values of formulas that store no result, by row and column.</summary>
            public IReadOnlyDictionary<(int Row, int Column), object?>? FormulaValues { get; set; }
            public WorksheetDrawingFilter? DrawingFilter { get; set; }
            public ExcelCellTextMeasurer? TextMeasurer { get; set; }
            public RepeatedPdfCells RepeatedCells { get; } = new();
            public Dictionary<WorksheetChartExportData, OfficeDrawing> ChartRenderings { get; } = new();
            public HashSet<WorksheetChartExportData> ReportedCharts { get; } = new();
            public double[]? RowHeightPrefix { get; set; }
            public double[]? ColumnWidthPrefix { get; set; }
        }

        private sealed class SheetExportData {
            public SheetExportData(object?[,] values, ExcelCellStyleInfo?[,]? styles, ExcelHyperlinkInfo?[,]? hyperlinks, SheetCellReferences? cellReferences, MergeLayoutData? mergedCells, ColumnLayoutData? columnWidths, RowLayoutData? rowHeights, int headerRowCount, int firstBodyRowNumber, IReadOnlyList<ExcelTableVisual> structuredTables, ConditionalFillData? conditionalFills = null, IReadOnlyList<int>? printTitleColumnIndexes = null, IReadOnlyList<int>? printTitleRowIndexes = null) {
                Values = values;
                Styles = styles;
                Hyperlinks = hyperlinks;
                CellReferences = cellReferences;
                MergedCells = mergedCells;
                ColumnWidths = columnWidths;
                RowHeights = rowHeights;
                HeaderRowCount = headerRowCount;
                FirstBodyRowNumber = firstBodyRowNumber;
                StructuredTables = structuredTables;
                ConditionalFills = conditionalFills;
                PrintTitleColumnIndexes = printTitleColumnIndexes ?? Array.Empty<int>();
                RepeatingRowIndexes = Enumerable.Range(0, Math.Min(Math.Max(0, headerRowCount), values.GetLength(0)))
                    .Concat(printTitleRowIndexes ?? Array.Empty<int>()).Distinct().OrderBy(row => row).ToArray();
                RepeatingRowSet = new HashSet<int>(RepeatingRowIndexes);
            }

            public object?[,] Values { get; }
            public ExcelCellStyleInfo?[,]? Styles { get; }
            public ExcelHyperlinkInfo?[,]? Hyperlinks { get; }
            public SheetCellReferences? CellReferences { get; }
            public MergeLayoutData? MergedCells { get; }
            public ColumnLayoutData? ColumnWidths { get; }
            public RowLayoutData? RowHeights { get; }
            public int HeaderRowCount { get; }
            public int FirstBodyRowNumber { get; }
            public IReadOnlyList<ExcelTableVisual> StructuredTables { get; }
            public ConditionalFillData? ConditionalFills { get; }
            public IReadOnlyList<int> PrintTitleColumnIndexes { get; }
            public IReadOnlyList<int> RepeatingRowIndexes { get; }
            public HashSet<int> RepeatingRowSet { get; }
            /// <summary>The runs of the cells with mixed formatting, by cell reference.</summary>
            public IReadOnlyDictionary<string, IReadOnlyList<ExcelRichTextRun>>? RichText { get; set; }
        }

        private sealed class ConditionalFillData {
            public ConditionalFillData(IReadOnlyDictionary<(int Row, int Column), string> fillColors, IReadOnlyDictionary<(int Row, int Column), ConditionalDataBarCell> dataBars, IReadOnlyDictionary<(int Row, int Column), ConditionalIconCell> icons) {
                FillColors = fillColors;
                DataBars = dataBars;
                Icons = icons;
            }

            public IReadOnlyDictionary<(int Row, int Column), string> FillColors { get; }
            public IReadOnlyDictionary<(int Row, int Column), ConditionalDataBarCell> DataBars { get; }
            public IReadOnlyDictionary<(int Row, int Column), ConditionalIconCell> Icons { get; }
        }

        private sealed class ConditionalDataBarCell {
            public ConditionalDataBarCell(string color, string? endColor, double startRatio, double ratio, bool fadesLeft) {
                Color = color;
                EndColor = endColor;
                FadesLeft = fadesLeft;
                StartRatio = startRatio;
                Ratio = ratio;
            }

            public string Color { get; }
            /// <summary>The color a bar fades to, or null for a bar of one color.</summary>
            public string? EndColor { get; }
            /// <summary>Whether the bar of a negative value fades from right to left.</summary>
            public bool FadesLeft { get; }
            public double StartRatio { get; }
            public double Ratio { get; }
        }

        private sealed class ConditionalIconCell {
            public ConditionalIconCell(OfficeConditionalIconKind kind, bool showValue) {
                Kind = kind;
                ShowValue = showValue;
            }

            public OfficeConditionalIconKind Kind { get; }
            public bool ShowValue { get; }
        }

        private sealed class WorksheetImageExportData {
            public WorksheetImageExportData(byte[] bytes, double widthPoints, double heightPoints, string cellReference, int rowIndex, int columnIndex, double offsetXPoints, double offsetYPoints, double rotationDegrees, bool horizontalFlip, bool verticalFlip, string? alternativeText, global::OfficeIMO.OfficeImageSourceCrop? sourceCrop, string? linkUri) {
                Bytes = bytes;
                WidthPoints = widthPoints;
                HeightPoints = heightPoints;
                CellReference = cellReference;
                RowIndex = rowIndex;
                ColumnIndex = columnIndex;
                OffsetXPoints = offsetXPoints;
                OffsetYPoints = offsetYPoints;
                RotationDegrees = rotationDegrees;
                HorizontalFlip = horizontalFlip;
                VerticalFlip = verticalFlip;
                AlternativeText = alternativeText;
                SourceCrop = sourceCrop;
                LinkUri = linkUri;
            }

            public byte[] Bytes { get; }
            public double WidthPoints { get; set; }
            public double HeightPoints { get; set; }
            /// <summary>The picture on the sheet.</summary>
            public ExcelImage? Source { get; set; }
            /// <summary>The cells of the object this is the picture of. Its size follows from the cells of the PDF once their sizes are known.</summary>
            public ExcelVisibleDrawingAnchor? ObjectCells { get; set; }
            public string CellReference { get; }
            public int RowIndex { get; }
            public int ColumnIndex { get; }
            public (double X, double Y)? Absolute { get; set; }
            /// <summary>The order in the drawing layer. The picture of an embedded object lies below the drawings.</summary>
            public int Order { get; set; } = -1;
            public double OffsetXPoints { get; set; }
            public double OffsetYPoints { get; set; }
            public double RotationDegrees { get; }
            public bool HorizontalFlip { get; }
            public bool VerticalFlip { get; }
            public string? AlternativeText { get; }
            public global::OfficeIMO.OfficeImageSourceCrop? SourceCrop { get; }
            public string? LinkUri { get; }
        }

        private sealed class WorksheetGeometryData {
            public WorksheetGeometryData(
                int firstRow,
                int firstColumn,
                int lastRow,
                int lastColumn,
                double? defaultColumnWidth,
                double baseColumnWidth,
                double defaultRowHeight,
                IReadOnlyList<ExcelColumnInfo> columns,
                IReadOnlyList<ExcelRowInfo> rows,
                bool useWorksheetColumnWidths,
                bool useWorksheetRowHeights,
                bool respectHiddenRowsAndColumns, bool defaultRowsHidden) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
                DefaultColumnWidth = defaultColumnWidth ?? 8.43D;
                HasExplicitDefaultColumnWidth = defaultColumnWidth.HasValue;
                BaseColumnWidth = baseColumnWidth;
                DefaultRowHeight = defaultRowHeight;
                Columns = columns;
                Rows = rows;
                RowsByIndex = new Dictionary<int, ExcelRowInfo>();
                foreach (ExcelRowInfo row in rows) RowsByIndex[row.Index] = row;
                UseWorksheetColumnWidths = useWorksheetColumnWidths;
                UseWorksheetRowHeights = useWorksheetRowHeights;
                RespectHiddenRowsAndColumns = respectHiddenRowsAndColumns;
                HidesUndefinedRows = respectHiddenRowsAndColumns && defaultRowsHidden;
            }

            public int FirstRow { get; }
            public int FirstColumn { get; }
            public int LastRow { get; }
            public int LastColumn { get; }
            public double DefaultColumnWidth { get; }
            public bool HasExplicitDefaultColumnWidth { get; }
            public double BaseColumnWidth { get; }
            private double? _digitWidth, _knownDigitWidth;
            private Func<int, double>? _automaticRowHeight;
            private List<double>? _columnEnds, _rowEnds;

            public double? MaximumDigitWidthPoints {
                get => _digitWidth;
                set { _digitWidth = value; _columnEnds = null; }
            }
            /// <summary>The digit width of a known workbook font that the PDF has no program of, so its columns are as wide as with the font.</summary>
            public double? KnownDigitWidthPoints {
                get => _knownDigitWidth;
                set { _knownDigitWidth = value; _columnEnds = null; }
            }
            /// <summary>The digit width of the workbook font in pixels, for columns without a stated width when the PDF has no program of that font.</summary>
            public Lazy<double>? WorkbookDigitWidthPixels { get; set; }

            /// <summary>
            /// The factors by which Excel prints the columns and rows wider and higher than it shows them. The sizes Excel shows
            /// are the base of both, so a sheet with these factors ignores the digit widths above.
            /// </summary>
            public (double Columns, double Rows)? PrintScale {
                get => _printScale;
                set { _printScale = value; _columnEnds = _rowEnds = null; }
            }
            private (double Columns, double Rows)? _printScale;

            /// <summary>The printed length in points of a horizontal distance on the sheet in pixels.</summary>
            public double PrintedWidth(double pixels) => pixels * 0.75D * (_printScale?.Columns ?? 1D);

            /// <summary>The printed length in points of a vertical distance on the sheet in pixels.</summary>
            public double PrintedHeight(double pixels) => pixels * 0.75D * (_printScale?.Rows ?? 1D);

            /// <summary>Excel's automatic height for a source row without a stored height, or zero when it has the default height.</summary>
            public Func<int, double>? AutomaticRowHeight {
                get => _automaticRowHeight;
                set { _automaticRowHeight = value; _rowEnds = null; }
            }

            // Resolve in PDF points, with the same hidden cells, widths and heights
            // used for layout. Font registration can refine these after filtering.
            public (int Row, int Column, double X, double Y) AbsoluteOrigin(double x, double y) {
                var column = Locate(_columnEnds ??= new List<double>(), x, horizontal: true);
                var row = Locate(_rowEnds ??= new List<double>(), y, horizontal: false);
                return (row.Index, column.Index, column.Offset, row.Offset);
            }

            // An absolute position measured from the start of a cell chosen earlier.
            public (double X, double Y) AbsoluteOffset(double x, double y, int row, int column) {
                var columns = _columnEnds ??= new List<double>();
                var rows = _rowEnds ??= new List<double>();
                while (columns.Count < column - 1) AddEnd(columns, horizontal: true);
                while (rows.Count < row - 1) AddEnd(rows, horizontal: false);
                return (x - (column <= 1 ? 0D : columns[column - 2]), y - (row <= 1 ? 0D : rows[row - 2]));
            }

            private void AddEnd(List<double> ends, bool horizontal) {
                int next = ends.Count + 1;
                double extent = horizontal ? GetWorksheetColumnWidthPoints(this, next) : GetWorksheetRowHeightPoints(this, next);
                ends.Add((ends.Count == 0 ? 0D : ends[ends.Count - 1]) + extent);
            }

            private (int Index, double Offset) Locate(List<double> ends, double position, bool horizontal) {
                const int limit = ExcelImageExportLimits.MaximumAnchorSpanCells;
                while (ends.Count < limit && (ends.Count == 0 || ends[ends.Count - 1] <= position)) AddEnd(ends, horizontal);
                // Upper bound also skips runs of zero-sized cells at a boundary.
                int low = 0, high = ends.Count - 1;
                while (low < high) {
                    int middle = (low + high) / 2;
                    if (ends[middle] <= position) low = middle + 1;
                    else high = middle;
                }
                return (low + 1, position - (low == 0 ? 0D : ends[low - 1]));
            }
            public double DefaultRowHeight { get; }
            public IReadOnlyList<ExcelColumnInfo> Columns { get; }
            public IReadOnlyList<ExcelRowInfo> Rows { get; }
            public Dictionary<int, ExcelRowInfo> RowsByIndex { get; }
            public bool UseWorksheetColumnWidths { get; }
            public bool UseWorksheetRowHeights { get; }
            public bool RespectHiddenRowsAndColumns { get; }
            /// <summary>Whether the rows that the sheet does not define take no space.</summary>
            public bool HidesUndefinedRows { get; }
        }

        /// <summary>Which drawings of a worksheet a PDF leaves out: those in hidden cells alone and those outside the exported range.</summary>
        private sealed class WorksheetDrawingFilter {
            internal WorksheetDrawingFilter(ExcelWorksheetGeometryIndex? hiddenCells, bool defaultRowsHidden, ExportedCellSet? exportedCells) {
                HiddenCells = hiddenCells;
                DefaultRowsHidden = defaultRowsHidden;
                ExportedCells = exportedCells;
            }

            /// <summary>The sheet's cells when the PDF leaves out hidden rows and columns.</summary>
            internal ExcelWorksheetGeometryIndex? HiddenCells { get; }
            /// <summary>Whether the rows that the sheet does not define are hidden.</summary>
            internal bool DefaultRowsHidden { get; }
            private ExportedCellSet? ExportedCells { get; }
            internal int HiddenDrawings { get; set; }

            internal bool Exports(int row, int column) => ExportedCells == null || ExportedCells.Contains(row, column);
        }

        private sealed class WorksheetChartExportData {
            public WorksheetChartExportData(ExcelChartInfo snapshot) {
                Snapshot = snapshot;
            }

            public ExcelChartInfo Snapshot { get; set; }
            public ExcelChart? Source { get; set; }
            public int Order { get; set; }
            public int GroupMember { get; set; }
        }

        private sealed class RangeExportData {
            public RangeExportData(object?[,] values, ExcelCellStyleInfo?[,]? styles, ExcelHyperlinkInfo?[,]? hyperlinks, SheetCellReferences? cellReferences, MergeLayoutData? mergedCells, ColumnLayoutData? columnWidths, RowLayoutData? rowHeights) {
                Values = values;
                Styles = styles;
                Hyperlinks = hyperlinks;
                CellReferences = cellReferences;
                MergedCells = mergedCells;
                ColumnWidths = columnWidths;
                RowHeights = rowHeights;
            }

            public object?[,] Values { get; }
            public ExcelCellStyleInfo?[,]? Styles { get; }
            public ExcelHyperlinkInfo?[,]? Hyperlinks { get; }
            public SheetCellReferences? CellReferences { get; }
            public MergeLayoutData? MergedCells { get; }
            public ColumnLayoutData? ColumnWidths { get; }
            public RowLayoutData? RowHeights { get; }
        }

        private sealed class VisibilityLayoutData {
            public VisibilityLayoutData(List<int> rowOffsets, List<int> columnOffsets, int originalRowCount, int originalColumnCount) {
                RowOffsets = rowOffsets;
                ColumnOffsets = columnOffsets;
                OriginalRowCount = originalRowCount;
                OriginalColumnCount = originalColumnCount;
            }

            public List<int> RowOffsets { get; }
            public List<int> ColumnOffsets { get; }
            public int OriginalRowCount { get; }
            public int OriginalColumnCount { get; }
        }

        private sealed class ColumnLayoutData {
            public ColumnLayoutData(List<double> widthWeights, double approximateWidthPoints) {
                WidthWeights = widthWeights;
                ApproximateWidthPoints = approximateWidthPoints;
            }

            public List<double> WidthWeights { get; }
            public double ApproximateWidthPoints { get; }
        }

        private sealed class RowLayoutData {
            public RowLayoutData(List<double?> minHeights) {
                MinHeights = minHeights;
            }

            public List<double?> MinHeights { get; }
        }

        private sealed class TableAxisChunk {
            public TableAxisChunk(int start, int count) {
                Start = start;
                Count = count;
            }

            public int Start { get; }
            public int Count { get; }
        }

        private sealed class TableChunk {
            public TableChunk(IReadOnlyList<int> rowIndexes, int headerRowCount, int startColumn, int columnCount, IReadOnlyList<int>? columnIndexes = null) {
                RowIndexes = rowIndexes;
                HeaderRowCount = headerRowCount;
                StartColumn = startColumn;
                ColumnCount = columnCount;
                ColumnIndexes = columnIndexes ?? Enumerable.Range(startColumn, columnCount).ToArray();
            }

            public IReadOnlyList<int> RowIndexes { get; }
            public int HeaderRowCount { get; }
            public int StartColumn { get; }
            public int ColumnCount { get; }
            public IReadOnlyList<int> ColumnIndexes { get; }

            /// <summary>The worksheet row of each entry in <see cref="RowIndexes"/>, read once for all the objects placed on the page.</summary>
            public int[] GetSourceRows(SheetCellReferences references) =>
                _sourceRows ??= RowIndexes.Select(row => references.SourceRow(row)).ToArray();

            /// <summary>The worksheet column of each entry in <see cref="ColumnIndexes"/>.</summary>
            public int[] GetSourceColumns(SheetCellReferences references, int rows) =>
                _sourceColumns ??= ColumnIndexes.Select(column => GetOriginalColumnNumber(references, column, rows)).ToArray();

            private int[]? _sourceRows, _sourceColumns;
        }

        private sealed class MergeLayoutData {
            private readonly int[,] _mergeIndexes;
            private readonly List<MergeRegion> _regions = new();

            public MergeLayoutData(int rowCount, int columnCount) {
                _mergeIndexes = new int[rowCount, columnCount];
            }

            public bool HasAny { get; private set; }

            public void SetSpan(int row, int column, int rowSpan, int columnSpan, PdfCore.PdfTableCellViewport? textViewport = null, string? imageAnchorReference = null) {
                if (row < 0 || column < 0 || row >= _mergeIndexes.GetLength(0) || column >= _mergeIndexes.GetLength(1)) {
                    return;
                }

                rowSpan = Math.Min(rowSpan, _mergeIndexes.GetLength(0) - row);
                columnSpan = Math.Min(columnSpan, _mergeIndexes.GetLength(1) - column);
                if (rowSpan <= 0 || columnSpan <= 0 || rowSpan == 1 && columnSpan == 1 && textViewport == null) {
                    return;
                }

                _regions.Add(new MergeRegion(row, column, new MergeSpan(rowSpan, columnSpan, textViewport, imageAnchorReference)));
                for (int r = row; r < row + rowSpan; r++) {
                    for (int c = column; c < column + columnSpan; c++) {
                        _mergeIndexes[r, c] = _regions.Count;
                    }
                }

                HasAny = true;
            }

            public MergeRegion? GetRegion(int row, int column) {
                if (row < 0 || column < 0 || row >= _mergeIndexes.GetLength(0) || column >= _mergeIndexes.GetLength(1)) return null;
                int index = _mergeIndexes[row, column];
                return index == 0 ? null : _regions[index - 1];
            }

            public MergeSpan? GetSpan(int row, int column) => GetRegion(row, column) is { } region && region.Row == row && region.Column == column ? region.Span : null;
            public bool IsContinuation(int row, int column) => GetRegion(row, column) is { } region && (region.Row != row || region.Column != column);

            public void CopyTo(MergeLayoutData target, int rowOffset, int columnOffset = 0) {
                foreach (MergeRegion region in _regions)
                    target.SetSpan(region.Row + rowOffset, region.Column + columnOffset, region.Span.RowSpan, region.Span.ColumnSpan, region.Span.Viewport, region.Span.ImageAnchorReference);
            }
        }

        private sealed class MergeRegion {
            public MergeRegion(int row, int column, MergeSpan span) { Row = row; Column = column; Span = span; }
            public int Row { get; }
            public int Column { get; }
            public MergeSpan Span { get; }
        }

        private sealed class MergeSpan {
            public MergeSpan(int rowSpan, int columnSpan, PdfCore.PdfTableCellViewport? textViewport = null, string? imageAnchorReference = null) {
                RowSpan = rowSpan;
                ColumnSpan = columnSpan;
                Viewport = textViewport;
                ImageAnchorReference = imageAnchorReference;
            }

            public int RowSpan { get; }
            public int ColumnSpan { get; }
            public PdfCore.PdfTableCellViewport? Viewport { get; }
            public string? ImageAnchorReference { get; }
        }
    }
}
