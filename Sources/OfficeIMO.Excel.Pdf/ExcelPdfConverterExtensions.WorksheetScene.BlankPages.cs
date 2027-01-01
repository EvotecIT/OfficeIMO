namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// Leaves out the pages between and after the content on which nothing shows. The first page stays, so that every
        /// exported sheet has one.
        /// </summary>
        private static IReadOnlyList<TableChunk> LeaveOutBlankPages(WorksheetPdfExportPlan plan, IReadOnlyList<TableChunk> chunks,
            CancellationToken cancellationToken) {
            SheetExportData data = plan.ExportData;
            if (chunks.Count < 2 || plan.Images.Count > 0 || plan.Charts.Count > 0 || plan.DrawingObjects.Count > 0
                || plan.PrintOptions?.PrintGridLines == true || plan.PrintOptions?.PrintHeadings == true
                || data.StructuredTables.Count > 0 || data.ConditionalFills is { } fills
                    && (fills.FillColors.Count > 0 || fills.DataBars.Count > 0 || fills.Icons.Count > 0)) return chunks;
            int rows = data.Values.GetLength(0), columns = data.Values.GetLength(1);
            var offsets = new double[columns + 1];
            for (int column = 0; column < columns; column++) offsets[column + 1] = offsets[column] + GetExportedColumnWidthPoints(plan, column);
            // For each row: the columns searched for text so far, and the number of the last one with text, counted from one.
            int[] searched = new int[rows], lastText = new int[rows];
            var kept = new List<TableChunk>(chunks.Count);
            foreach (TableChunk chunk in chunks) {
                cancellationToken.ThrowIfCancellationRequested();
                if (ShowsAnything(chunk)) kept.Add(chunk);
            }
            if (kept.Count == 0) kept.Add(chunks[0]);
            return kept;

            bool ShowsAnything(TableChunk chunk) {
                foreach (int row in chunk.RowIndexes) {
                    // Titles that repeat do not make a page worth printing.
                    if (data.RepeatingRowSet.Contains(row) && chunk.RowIndexes.Count > data.RepeatingRowIndexes.Count) continue;
                    for (int column = chunk.StartColumn; column < chunk.StartColumn + chunk.ColumnCount; column++)
                        if (HasText(row, column) || IsPainted(data.Styles?[row, column])) return true;
                    if (ReachesFromTheLeft(row, chunk.StartColumn)) return true;
                }
                return false;
            }

            bool HasText(int row, int column) {
                if (data.MergedCells?.GetRegion(row, column) is { } region) (row, column) = (region.Row, region.Column);
                return data.Values[row, column] is { } value && value.ToString()!.Length > 0;
            }

            // Text that does not wrap runs on over the blank cells next to it. A wide estimate only keeps a page too many.
            // The pages of a row come from left to right, so each search for its last text goes on where the one before ended.
            bool ReachesFromTheLeft(int row, int startColumn) {
                if (startColumn < searched[row]) (searched[row], lastText[row]) = (0, 0);
                for (int column = searched[row]; column < startColumn; column++)
                    if (data.Values[row, column]?.ToString() is { Length: > 0 }) lastText[row] = column + 1;
                searched[row] = startColumn;
                if (lastText[row] == 0) return false;
                int source = lastText[row] - 1;
                ExcelCellStyleInfo? style = data.Styles?[row, source];
                return style?.WrapsLines != true && data.Values[row, source]!.ToString()!.Length * (style?.FontSize?.ToPoints() ?? 11D) * 0.75D
                    > offsets[startColumn] - offsets[source];
            }

            static bool IsPainted(ExcelCellStyleInfo? style) {
                if (style == null) return false;
                if (style.Border != null) return true;
                if (!ExcelTableHeaderVisualStyleResolver.HasDirectFill(style)) return false;
                return style.FillPatternToken is not (null or "" or "solid")
                    || style.FillColorArgb is not { } color || !color.EndsWith("FFFFFF", StringComparison.OrdinalIgnoreCase);
            }
        }
    }
}
