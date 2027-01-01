namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>Adds the title rows and columns that are read beside each range, once for every range they repeat on.</summary>
        private static void AddRepeatedTitleRanges(ExcelSheet? sheet, List<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges, ExcelPdfExportOptions options) {
            ExcelPrintTitles? titles = sheet?.PageSetup.PrintTitles;
            bool rows = titles?.HasRows == true && options.Uses(ExcelPdfWorksheetFeatures.PrintTitleRows);
            bool columns = titles?.HasColumns == true && options.Uses(ExcelPdfWorksheetFeatures.PrintTitleColumns);
            int count = rows || columns ? ranges.Count : 0;
            for (int index = 0; index < count; index++) {
                var range = ranges[index];
                bool above = rows && titles!.FirstRow!.Value < range.FirstRow;
                bool beside = columns && titles!.FirstColumn!.Value < range.FirstColumn;
                int lastTitleRow = above ? Math.Min(titles!.LastRow!.Value, range.FirstRow - 1) : 0;
                int lastTitleColumn = beside ? Math.Min(titles!.LastColumn!.Value, range.FirstColumn - 1) : 0;
                if (above) ranges.Add((titles!.FirstRow!.Value, range.FirstColumn, lastTitleRow, range.LastColumn));
                if (beside) ranges.Add((range.FirstRow, titles!.FirstColumn!.Value, range.LastRow, lastTitleColumn));
                if (above && beside) ranges.Add((titles!.FirstRow!.Value, titles.FirstColumn!.Value, lastTitleRow, lastTitleColumn));
            }
        }

        /// <summary>Admits the ranges of one export by their used cells, before any of them is read.</summary>
        private sealed class WorksheetCellBudget {
            private readonly ExcelPdfExportOptions _options;
            private readonly List<(ExcelSheet? Sheet, IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> Ranges)> _uncounted = new();
            private long _positions;
            private long _usedCells;
            private long _blankPositions;

            internal WorksheetCellBudget(ExcelPdfExportOptions options) => _options = options;

            /// <summary>Adds the ranges of one sheet. Without a sheet to count in, every position counts as used.</summary>
            internal void Admit(ExcelSheet? sheet, IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges) {
                _uncounted.Add((sheet, ranges));
                AddPositions(CountPositions(ranges));
            }

            /// <summary>
            /// Extends a range to cell A1. The blank cells have an allowance of their own, so they never keep the content of this or
            /// a later sheet from being exported. A range whose blank cells no longer fit stays as it is.
            /// </summary>
            internal string StartAtFirstCell(string range) {
                if (!ExcelA1.TryParseRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) return range;
                long positions = (long)lastRow * lastColumn, blank = positions - (long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1);
                if (positions > _options.MaxWorksheetPositions || blank > _options.MaxMaterializedWorksheetCells - _blankPositions) return range;
                _blankPositions += blank;
                return ToA1Range(1, 1, lastRow, lastColumn);
            }

            private static long CountPositions(IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges) =>
                ranges.Sum(static range => (long)(range.LastRow - range.FirstRow + 1) * (range.LastColumn - range.FirstColumn + 1));

            private void AddPositions(long positions) {
                if (positions > _options.MaxWorksheetPositions - _positions)
                    throw Exceeded("Worksheet PDF export ranges span more than " + _options.MaxWorksheetPositions.ToString("N0", System.Globalization.CultureInfo.InvariantCulture) +
                        " positions, used or empty. Set MaxMaterializedWorksheetCells to allow eight times its value.");
                _positions += positions;
                if (_positions <= _options.MaxMaterializedWorksheetCells) return;
                // The ranges are counted only once their positions alone no longer fit.
                foreach (var (sheet, ranges) in _uncounted)
                    _usedCells += sheet?.CountStoredCells(ranges, _options.CancellationToken) ?? CountPositions(ranges);
                _uncounted.Clear();
                if (_usedCells > _options.MaxMaterializedWorksheetCells) throw Exceeded("Worksheet PDF export exceeds MaxMaterializedWorksheetCells.");
            }

            private OfficeLimitExceededException Exceeded(string message) =>
                new(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", _options.MaxMaterializedWorksheetCells, message: message);
        }
    }
}
