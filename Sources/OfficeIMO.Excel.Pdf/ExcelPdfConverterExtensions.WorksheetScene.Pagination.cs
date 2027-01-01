namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static IReadOnlyList<TableChunk> CreateWorksheetSceneChunks(
            WorksheetPdfExportPlan plan, ExcelPdfExportOptions options, RepeatedTitleAllowance repeatedTitles, int columns,
            double availableWidth, double availableHeight, double scale) {
            long maximumProjectedCells = repeatedTitles.GetMaxProjectedCells(plan, columns);
            // A constrained fit axis controls its breaks; the unlimited axis retains manual breaks.
            IReadOnlyList<TableChunk> requested = CreateTableChunks(plan, options, columns,
                maximumProjectedCells,
                honorRowBreaks: !IsFitToHeight(plan.PageSetup), honorColumnBreaks: !IsFitToWidth(plan.PageSetup));
            var chunks = new List<TableChunk>();
            long projectedCells = 0;
            foreach (TableChunk requestedChunk in requested) {
                var columnSegments = SplitWorksheetColumns(plan, requestedChunk.StartColumn,
                    requestedChunk.ColumnCount, availableWidth / scale);
                var rowSegments = SplitWorksheetRows(plan, requestedChunk.RowIndexes,
                    requestedChunk.HeaderRowCount, availableHeight / scale, maximumProjectedCells);
                IReadOnlyList<int> titles = plan.ExportData.PrintTitleColumnIndexes;
                int repeatedColumns = 0;
                foreach ((int startColumn, int columnCount) in columnSegments) {
                    while (repeatedColumns < titles.Count && titles[repeatedColumns] < startColumn) repeatedColumns++;
                    foreach (IReadOnlyList<int> rowIndexes in rowSegments) {
                        long cells = (long)rowIndexes.Count * (columnCount + repeatedColumns);
                        if (cells > maximumProjectedCells - projectedCells)
                            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", maximumProjectedCells, message: "Worksheet page projection exceeds the supported cell budget.");
                        projectedCells += cells;
                        chunks.Add(new TableChunk(rowIndexes, GetChunkHeaderRowCount(plan, rowIndexes),
                            startColumn, columnCount, CreateChunkColumnIndexes(plan, startColumn, columnCount)));
                    }
                }
            }
            repeatedTitles.Use(plan, columns, projectedCells);
            // An all-header chunk still has a source position. A zero fallback would
            // move a middle title-only page ahead of earlier body pages.
            int BodyRow(TableChunk chunk) => chunk.HeaderRowCount < chunk.RowIndexes.Count
                ? chunk.RowIndexes[chunk.HeaderRowCount]
                : chunk.RowIndexes.LastOrDefault();
            TableChunk[] ordered = plan.PageSetup?.PageOrder == ExcelPageOrder.OverThenDown
                ? chunks.OrderBy(BodyRow).ThenBy(chunk => chunk.StartColumn).ToArray()
                : chunks.OrderBy(chunk => chunk.StartColumn).ThenBy(BodyRow).ToArray();
            return plan.LeavesOutBlankPages && string.IsNullOrEmpty(options.EmptyCellText) ? LeaveOutBlankPages(plan, ordered, options.CancellationToken) : ordered;
        }

        private static double ResolveWorksheetPlanScale(WorksheetPdfExportPlan plan, RepeatedTitleAllowance repeatedTitles, int columns, double availableWidth, double availableHeight,
            WorksheetPrintGrid? printGrid) {
            if (!ExcelPageSetupGeometry.HasFitToPageScale(plan.PageSetup)) return GetWorksheetAuthoredScale(plan.PageSetup);
            double scale = 1D;
            // Fit before choosing page breaks. A retained banner/chart can extend beyond
            // the last cell; shrinking it only while painting leaves spurious pages.
            var wholeSheet = new TableChunk(Enumerable.Range(0, plan.ExportedRows).ToArray(),
                plan.ExportData.HeaderRowCount, 0, columns);
            List<double> widths = CreateWorksheetSceneColumnWidths(plan, wholeSheet);
            List<double> heights = CreateWorksheetSceneRowHeights(plan, wholeSheet);
            WorksheetSceneBounds objects = MeasureWorksheetObjects(plan, wholeSheet, widths, heights);
            if (IsFitToWidth(plan.PageSetup)) {
                scale = LimitScale(Math.Max(widths.Sum(), objects.Right) - objects.Left, plan.PageSetup!.FitToWidth!.Value, AvailableWidth);
                scale = FindWorksheetFitScale(scale, candidate => SplitWorksheetColumns(plan, 0, columns, AvailableWidth(candidate) / candidate).Count,
                    plan.PageSetup!.FitToWidth!.Value);
            }
            if (IsFitToHeight(plan.PageSetup)) {
                scale = LimitScale(Math.Max(heights.Sum(), objects.Bottom) - objects.Top, plan.PageSetup!.FitToHeight!.Value, AvailableHeight);
                var rows = Enumerable.Range(0, plan.ExportedRows).ToArray();
                long maximumProjectedCells = repeatedTitles.GetMaxProjectedCells(plan, columns);
                scale = FindWorksheetFitScale(scale, candidate => {
                    try {
                        return SplitWorksheetRows(plan, rows, plan.ExportData.HeaderRowCount, AvailableHeight(candidate) / candidate, maximumProjectedCells).Count;
                    } catch (OfficeLimitExceededException) {
                        // Titles that leave little room repeat on many pages. A smaller scale can still fit.
                        return int.MaxValue;
                    }
                }, plan.PageSetup!.FitToHeight!.Value);
            }
            return scale;

            double AvailableWidth(double candidate) => Math.Max(1D, availableWidth - (printGrid?.Room(candidate).Width ?? 0D));
            double AvailableHeight(double candidate) => Math.Max(1D, availableHeight - (printGrid?.Room(candidate).Height ?? 0D));

            // Headings shrink with the sheet, so the room for its cells depends on the scale. The first step and every second one after it end on the small side.
            double LimitScale(double size, uint pages, Func<double, double> available) {
                double limit = Math.Min(scale, available(scale) * pages / Math.Max(1D, size));
                for (int step = 0; printGrid != null && step < 4; step++) limit = Math.Min(scale, available(limit) * pages / Math.Max(1D, size));
                return limit;
            }
        }

        private static double FindWorksheetFitScale(double upper, Func<double, int> pageCount, uint targetPages) {
            if (pageCount(upper) <= targetPages) return upper;
            double lower = 0.05D;
            for (int iteration = 0; iteration < 20; iteration++) {
                double candidate = (lower + upper) / 2D;
                if (pageCount(candidate) <= targetPages) lower = candidate;
                else upper = candidate;
            }
            return lower;
        }

        // Widths and margins are rounded on their way to points, so columns that fill the page exactly can add up to a hair more.
        private const double WorksheetPageFitTolerance = 0.1D;

        private static IReadOnlyList<(int Start, int Count)> SplitWorksheetColumns(
            WorksheetPdfExportPlan plan, int startColumn, int columnCount, double maximumWidth) {
            if (columnCount <= 0) return new[] { (startColumn, columnCount) };
            var result = new List<(int Start, int Count)>();
            int segmentStart = startColumn;
            int segmentCount = 0;
            double segmentWidth = 0D;
            IReadOnlyList<int> titles = plan.ExportData.PrintTitleColumnIndexes;
            int titleIndex = 0;
            double titleWidth = 0D;
            for (int column = startColumn; column < startColumn + columnCount; column++) {
                while (titleIndex < titles.Count && titles[titleIndex] < segmentStart)
                    titleWidth += GetExportedColumnWidthPoints(plan, titles[titleIndex++]);
                double width = GetExportedColumnWidthPoints(plan, column);
                if (segmentCount > 0 && segmentWidth + width + titleWidth > maximumWidth + WorksheetPageFitTolerance) {
                    result.Add((segmentStart, segmentCount));
                    segmentStart = column;
                    segmentCount = 0;
                    segmentWidth = 0D;
                }
                segmentWidth += width;
                segmentCount++;
            }
            if (segmentCount > 0) result.Add((segmentStart, segmentCount));
            return result;
        }

        private static IReadOnlyList<IReadOnlyList<int>> SplitWorksheetRows(
            WorksheetPdfExportPlan plan, IReadOnlyList<int> rowIndexes, int headerRowCount, double maximumHeight, long maximumProjectedCells) {
            if (rowIndexes.Count == 0) return new[] { rowIndexes };
            int headerRows = Math.Min(headerRowCount, rowIndexes.Count);
            var initialHeaderIndexes = rowIndexes.Take(headerRows).ToArray();
            if (headerRows == rowIndexes.Count) return new[] { rowIndexes };
            var result = new List<IReadOnlyList<int>>();
            var currentBody = new List<int>();
            IReadOnlyList<int> headerIndexes = Array.Empty<int>();
            double bodyCapacity = maximumHeight;
            double currentHeight = 0D;
            long projectedIndexes = 0;
            int visitedTitleCount = 0;
            IReadOnlyList<int> repeating = plan.ExportData.RepeatingRowIndexes;
            for (int index = headerRows; index < rowIndexes.Count; index++) {
                int row = rowIndexes[index];
                double height = GetExportedRowHeightPoints(plan, row);
                if (currentBody.Count > 0 && currentHeight + height > bodyCapacity) {
                    projectedIndexes += headerIndexes.Count + currentBody.Count;
                    if (projectedIndexes > maximumProjectedCells)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", maximumProjectedCells, message: "Worksheet repeated rows exceed the supported page projection budget.");
                    result.Add(headerIndexes.Concat(currentBody).ToList());
                    currentBody.Clear();
                    currentHeight = 0D;
                }
                if (currentBody.Count == 0) {
                    while (visitedTitleCount < repeating.Count && repeating[visitedTitleCount] < row) visitedTitleCount++;
                    if (projectedIndexes + visitedTitleCount + initialHeaderIndexes.Length > maximumProjectedCells)
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", maximumProjectedCells, message: "Worksheet repeated rows exceed the supported page projection budget.");
                    // Automatic page breaks can newly reach part or all of a middle title
                    // block, so repeat its visited rows and reserve their height on this page.
                    headerIndexes = initialHeaderIndexes.Concat(repeating.Take(visitedTitleCount))
                        .Distinct().OrderBy(title => title).ToArray();
                    bodyCapacity = Math.Max(1D, maximumHeight - headerIndexes.Sum(title => GetExportedRowHeightPoints(plan, title)));
                }
                currentBody.Add(row);
                currentHeight += height;
            }
            if (currentBody.Count > 0 || result.Count == 0) {
                if (headerIndexes.Count + currentBody.Count > maximumProjectedCells - projectedIndexes)
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxMaterializedWorksheetCells", maximumProjectedCells, message: "Worksheet repeated rows exceed the supported page projection budget.");
                result.Add(headerIndexes.Concat(currentBody).ToList());
            }
            return result;
        }
    }
}
