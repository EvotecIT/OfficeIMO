using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    internal sealed class ExcelWorksheetGeometryIndex {
        private const int MaximumColumnDefinitionWork = 100_000;
        private const int MaximumIndexedRows = 100_000;
        private const int MaximumOverflowRowDefinitionWork = 1_048_576;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private readonly ushort[] _columnIndexes;
        private readonly List<(double? Width, bool Hidden)> _columns;
        private readonly IReadOnlyDictionary<int, double> _rows;
        private OfficeXmlNode _sheetData;
        private readonly bool _rowIndexMayBeTruncated;
        private readonly double? _defaultColumnWidth;
        private readonly uint? _baseColumnWidth;
        private readonly double _maximumDigitWidth;
        private double _defaultRowHeightPoints;
        private int? _unstatedColumnWidthPixels;
        private double[]? _overflowRowHeights;

        private ExcelWorksheetGeometryIndex(
            ushort[] columnIndexes,
            List<(double? Width, bool Hidden)> columns,
            IReadOnlyDictionary<int, double> rows,
            OfficeXmlNode sheetData,
            bool rowIndexMayBeTruncated,
            OfficeXmlNode sheetFormat,
            double maximumDigitWidth,
            double defaultRowHeightPoints) {
            _columnIndexes = columnIndexes;
            _columns = columns;
            _rows = rows;
            _sheetData = sheetData;
            _rowIndexMayBeTruncated = rowIndexMayBeTruncated;
            _defaultColumnWidth = sheetFormat.DoubleAttribute("defaultColWidth");
            _baseColumnWidth = sheetFormat.UInt32Attribute("baseColWidth");
            _maximumDigitWidth = maximumDigitWidth;
            _defaultRowHeightPoints = defaultRowHeightPoints;
        }

        internal static ExcelWorksheetGeometryIndex Create(OfficeXmlNode worksheet, double maximumDigitWidth, bool snapshotRows = false, double unstatedRowHeight = 15D) {
            return Create(worksheet, worksheet.Child(Spreadsheet, "sheetData"), maximumDigitWidth, snapshotRows, unstatedRowHeight);
        }

        internal static ExcelWorksheetGeometryIndex Create(OfficeXmlNode worksheet, OfficeXmlNode sheetData, double maximumDigitWidth, bool snapshotRows = false,
            double unstatedRowHeight = 15D) {
            OfficeXmlNode format = worksheet.Child(Spreadsheet, "sheetFormatPr");
            double? defaultRowHeight = format.DoubleAttribute("defaultRowHeight");
            var columnIndexes = new ushort[16385];
            var columns = new List<(double? Width, bool Hidden)> { default };
            int remainingColumnWork = MaximumColumnDefinitionWork;
            foreach (OfficeXmlNode definition in worksheet.Child(Spreadsheet, "cols").Children(Spreadsheet, "col")) {
                if (remainingColumnWork <= 0) break;
                remainingColumnWork--;

                if (definition.UInt32Attribute("min") is not uint minimum ||
                    definition.UInt32Attribute("max") is not uint maximum ||
                    minimum == 0U || minimum > 16384U || maximum < minimum) {
                    continue;
                }

                ushort index = 0;
                int end = (int)Math.Min(16384U, maximum);
                for (int column = (int)minimum; column <= end && remainingColumnWork > 0; column++, remainingColumnWork--) {
                    if (columnIndexes[column] != 0) continue;
                    if (index == 0) {
                        index = (ushort)columns.Count;
                        columns.Add((definition.DoubleAttribute("width"), definition.BooleanAttribute("hidden") == true));
                    }
                    columnIndexes[column] = index;
                }
            }

            var rows = new Dictionary<int, double>();
            int processedRowDefinitions = 0;
            bool rowIndexMayBeTruncated = false;
            foreach (OfficeXmlNode row in sheetData.Children(Spreadsheet, "row")) {
                if (processedRowDefinitions >= MaximumIndexedRows) {
                    rowIndexMayBeTruncated = true;
                    break;
                }
                processedRowDefinitions++;

                if (row.UInt32Attribute("r") is uint index && index > 0U && index <= 1048576U && !rows.ContainsKey((int)index)) {
                    rows.Add((int)index, ReadRowHeight(row));
                }
            }

            var geometry = new ExcelWorksheetGeometryIndex(columnIndexes, columns, rows, sheetData, rowIndexMayBeTruncated,
                format, maximumDigitWidth, defaultRowHeight > 0D ? defaultRowHeight.Value : unstatedRowHeight);
            if (snapshotRows) {
                if (rowIndexMayBeTruncated) geometry.EnsureOverflowRowsIndexed();
                geometry._sheetData = default;
            }
            return geometry;
        }

        /// <summary>Whether rows that the sheet does not define have no height, as output that leaves out hidden cells needs. Set it before measuring.</summary>
        internal bool HidesUndefinedRows { get; set; }

        internal int GetSimpleColumnWidthPixels(int columnIndex) =>
            GetColumnWidthPixels(columnIndex, _maximumDigitWidth);

        internal int GetColumnWidthPixels(int columnIndex, double maximumDigitWidth) {
            (double? width, bool hidden) = GetColumn(columnIndex);
            return hidden ? 0 : ShownWidthPixels(width, maximumDigitWidth);
        }

        // The width of a column that is not hidden: its own, else the default of the sheet, else the one the workbook font gives.
        private int ShownWidthPixels(double? width, double maximumDigitWidth) =>
            _unstatedColumnWidthPixels is int unstated && !(width > 0D) && !(_defaultColumnWidth > 0D) && !(_baseColumnWidth > 0U)
                ? unstated : ExcelColumnGeometry.GetWidthPixels(width, _defaultColumnWidth, _baseColumnWidth, maximumDigitWidth);

        /// <summary>
        /// Uses sizes chosen for an export: the width of columns when neither they nor the sheet state one, and the height of rows
        /// without a height, in place of the default height of the sheet. Set it before measuring.
        /// </summary>
        internal void UseExportSizes(OfficeLength? columnWidth, OfficeLength? rowHeight) {
            if (columnWidth is OfficeLength width) _unstatedColumnWidthPixels = Math.Max(1, (int)Math.Round(width.ToPixels()));
            if (rowHeight is OfficeLength height) _defaultRowHeightPoints = height.ToPoints();
        }

        internal double DefaultRowHeightPoints => _defaultRowHeightPoints;

        /// <summary>
        /// The height in points that the content of a row without a height gives it, or zero for the default height. Without
        /// it such rows have the default height. Set it before measuring.
        /// </summary>
        internal Func<int, double>? AutomaticRowHeight { get; set; }

        /// <summary>The height in points of a row that stores none.</summary>
        internal double GetUnstoredRowHeightPoints(int rowIndex) =>
            AutomaticRowHeight?.Invoke(rowIndex) is double height && height > 0D ? height : _defaultRowHeightPoints;

        private (double? Width, bool Hidden) GetColumn(int columnIndex) =>
            columnIndex > 0 && columnIndex < _columnIndexes.Length ? _columns[_columnIndexes[columnIndex]] : default;

        /// <summary>Resolves the font-dependent Excel column metric as a physical image-anchor length.</summary>
        private readonly List<long> _columnStarts = new() { 0 };
        private readonly List<long> _rowStarts = new() { 0 };

        // Index only as far as the furthest drawing. Hidden cells share a start, so take the last match.
        internal (int Index, long OffsetEmu) MarkerAt(long distance, bool horizontal) {
            List<long> starts = horizontal ? _columnStarts : _rowStarts;
            int limit = horizontal ? ExcelA1.MaxColumns : ExcelA1.MaxRows;
            while (starts.Count < limit && starts[starts.Count - 1] <= distance) {
                long length = (horizontal ? GetColumnLength(starts.Count) : GetRowLength(starts.Count)).ToEmus();
                starts.Add(checked(starts[starts.Count - 1] + length));
            }
            int low = 0, high = starts.Count;
            while (low + 1 < high) {
                int middle = (low + high) / 2;
                if (starts[middle] <= distance) low = middle;
                else high = middle;
            }
            return (low, distance - starts[low]);
        }

        internal OfficeLength GetColumnLength(int columnIndex) => OfficeLength.Pixels(GetSimpleColumnWidthPixels(columnIndex));

        /// <summary>Retains native point-based row geometry as whole EMUs for image anchoring.</summary>
        internal OfficeLength GetRowLength(int rowIndex) => OfficeLength.Points(GetRowHeightPoints(rowIndex));

        /// <summary>Whether a row or column takes no space. <paramref name="defaultRowsHidden"/> covers rows the sheet does not define.</summary>
        internal bool IsHidden(int index, bool horizontal, bool defaultRowsHidden = false) {
            if (horizontal) return GetColumn(index).Hidden;
            if (!_rows.TryGetValue(index, out double height)) height = GetOverflowRowHeight(index);
            return height < 0D || defaultRowsHidden && double.IsNaN(height);
        }

        /// <summary>The length a hidden row or column has once it is shown.</summary>
        internal OfficeLength GetShownLength(int index, bool horizontal) {
            if (horizontal) return OfficeLength.Pixels(ShownWidthPixels(GetColumn(index).Width, _maximumDigitWidth));
            double height = _rows.TryGetValue(index, out double indexed) ? indexed : GetOverflowRowHeight(index);
            return height < 0D && !double.IsNegativeInfinity(height) ? OfficeLength.Points(-height) : OfficeLength.Points(height > 0D ? height : GetUnstoredRowHeightPoints(index));
        }

        internal int GetRowHeightPixels(int rowIndex) {
            double points = GetRowHeightPoints(rowIndex);
            return points <= 0D ? 0 : Math.Max(1, (int)Math.Round(points * 96D / 72D));
        }

        private double GetRowHeightPoints(int rowIndex) {
            double height = _rows.TryGetValue(rowIndex, out double indexed) ? indexed : GetOverflowRowHeight(rowIndex);
            return height < 0D || HidesUndefinedRows && double.IsNaN(height) ? 0D : height > 0D ? height : GetUnstoredRowHeightPoints(rowIndex);
        }

        private static double ReadRowHeight(OfficeXmlNode row) {
            double? height = row.DoubleAttribute("ht");
            // A negative height marks a hidden row and keeps the height it has once it is shown.
            if (row.BooleanAttribute("hidden") == true) return height > 0D ? -height.Value : double.NegativeInfinity;
            // Excel shows a stored height whether or not customHeight marks it as set by hand.
            return height > 0D ? height.Value : 0D;
        }

        // Not a number for a row the sheet does not define.
        private double GetOverflowRowHeight(int rowIndex) {
            if (!_rowIndexMayBeTruncated || rowIndex <= 0 || rowIndex > 1048576) {
                return double.NaN;
            }

            EnsureOverflowRowsIndexed();
            return _overflowRowHeights![rowIndex];
        }

        private void EnsureOverflowRowsIndexed() {
            if (_overflowRowHeights != null) {
                return;
            }

            var heights = new double[1048577];
            for (int index = 0; index < heights.Length; index++) heights[index] = double.NaN;
            int processedRowDefinitions = 0;
            foreach (OfficeXmlNode row in _sheetData.Children(Spreadsheet, "row")) {
                if (processedRowDefinitions >= MaximumOverflowRowDefinitionWork) {
                    break;
                }
                processedRowDefinitions++;

                if (row.UInt32Attribute("r") is not uint rowIndex || rowIndex == 0U || rowIndex > 1048576U ||
                    _rows.ContainsKey((int)rowIndex) || !double.IsNaN(heights[rowIndex])) {
                    continue;
                }

                heights[rowIndex] = ReadRowHeight(row);
            }

            _overflowRowHeights = heights;
        }
    }
}
