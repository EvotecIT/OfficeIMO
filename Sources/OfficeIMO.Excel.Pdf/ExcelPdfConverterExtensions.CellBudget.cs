namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        // An empty position holds no value but still takes room in the arrays of its range.
        private const int EmptyPositionsPerUsedCell = 8;

        /// <summary>The most positions, used or empty, that the ranges of one export may span.</summary>
        private static long GetMaximumWorksheetPositions(ExcelPdfExportOptions options) =>
            options.MaxMaterializedWorksheetCells > long.MaxValue / EmptyPositionsPerUsedCell
                ? long.MaxValue : options.MaxMaterializedWorksheetCells * EmptyPositionsPerUsedCell;

        /// <summary>The most cells the pages of one range may show: repeated titles can at most double a large range.</summary>
        private static long GetMaximumProjectedCells(WorksheetPdfExportPlan plan, ExcelPdfExportOptions options) =>
            Math.Max(options.MaxMaterializedWorksheetCells, 2L * plan.ExportData.Values.GetLength(0) * plan.ExportData.Values.GetLength(1));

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

            internal WorksheetCellBudget(ExcelPdfExportOptions options) => _options = options;

            /// <summary>Adds the ranges of one sheet. Without a sheet to count in, every position counts as used.</summary>
            internal void Admit(ExcelSheet? sheet, IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges) {
                _uncounted.Add((sheet, ranges));
                AddPositions(CountPositions(ranges));
            }

            private static long CountPositions(IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges) =>
                ranges.Sum(static range => (long)(range.LastRow - range.FirstRow + 1) * (range.LastColumn - range.FirstColumn + 1));

            private void AddPositions(long positions) {
                if (positions > GetMaximumWorksheetPositions(_options) - _positions) throw Exceeded();
                _positions += positions;
                if (_positions <= _options.MaxMaterializedWorksheetCells) return;
                // The ranges are counted only once their positions alone no longer fit.
                foreach (var (sheet, ranges) in _uncounted)
                    _usedCells += sheet?.CountStoredCells(ranges, _options.CancellationToken) ?? CountPositions(ranges);
                _uncounted.Clear();
                if (_usedCells > _options.MaxMaterializedWorksheetCells) throw Exceeded();
            }

            private OfficeLimitExceededException Exceeded() =>
                new(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", _options.MaxMaterializedWorksheetCells,
                    message: "Worksheet PDF export exceeds MaxMaterializedWorksheetCells.");
        }
    }
}
