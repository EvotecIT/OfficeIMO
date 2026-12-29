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

        /// <summary>Admits the ranges of one export by their used cells, before any of them is read.</summary>
        private sealed class WorksheetCellBudget {
            private readonly ExcelPdfExportOptions _options;
            private readonly List<(ExcelSheet? Sheet, int FirstRow, int FirstColumn, int LastRow, int LastColumn)> _uncounted = new();
            private long _positions;
            private long _usedCells;

            internal WorksheetCellBudget(ExcelPdfExportOptions options) => _options = options;

            /// <summary>Adds a range. Without a sheet to count in, every position counts as used.</summary>
            internal void Admit(ExcelSheet? sheet, int firstRow, int firstColumn, int lastRow, int lastColumn) {
                _uncounted.Add((sheet, firstRow, firstColumn, lastRow, lastColumn));
                AddPositions((long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1));
            }

            /// <summary>Adds repeated title cells read beside an admitted range.</summary>
            internal void AdmitTitles(long positions) {
                _usedCells += positions;
                AddPositions(positions);
            }

            private void AddPositions(long positions) {
                if (positions > GetMaximumWorksheetPositions(_options) - _positions) throw Exceeded();
                _positions += positions;
                if (_positions <= _options.MaxMaterializedWorksheetCells) return;
                // The ranges are counted only once their positions alone no longer fit.
                foreach (var range in _uncounted) {
                    _usedCells += range.Sheet?.CountStoredCells(range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn, _options.CancellationToken)
                        ?? (long)(range.LastRow - range.FirstRow + 1) * (range.LastColumn - range.FirstColumn + 1);
                }
                _uncounted.Clear();
                if (_usedCells > _options.MaxMaterializedWorksheetCells) throw Exceeded();
            }

            private OfficeLimitExceededException Exceeded() =>
                new(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", _options.MaxMaterializedWorksheetCells,
                    message: "Worksheet PDF export exceeds MaxMaterializedWorksheetCells.");
        }
    }
}
