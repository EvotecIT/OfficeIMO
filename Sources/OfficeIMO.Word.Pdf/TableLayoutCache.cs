namespace OfficeIMO.Word.Pdf {

    internal static class TableLayoutCache {
        private const int MaxTableGridColumns = 16_384;
        private const int MaxTableNestingDepth = 128;
        internal static TableLayout GetLayout(WordTable table) => GetLayout(table, depth: 0);

        private static TableLayout GetLayout(WordTable table, int depth) {
            if (depth >= MaxTableNestingDepth) {
                throw new InvalidDataException($"Table nesting exceeds the supported limit of {MaxTableNestingDepth} levels.");
            }

            IReadOnlyList<WordTableRow> sourceRows = WordPdfConverterExtensions.GetNativeVisibleTableRows(table);
            List<IReadOnlyList<WordTableCell>> rows = WordTableMatrix.Map(sourceRows).ToList();
            int[] rowStartColumns = ResolveRowGridOffsets(sourceRows, before: true);
            int[] rowTrailingColumns = ResolveRowGridOffsets(sourceRows, before: false);
            int skippedColumns = RemoveUnusedColumns(rows, rowStartColumns, rowTrailingColumns);
            int columnCount = ResolveColumnCount(table, rows, rowStartColumns, rowTrailingColumns);
            EnsureSupportedColumnCount(columnCount);
            float[] widths = new float[columnCount];
            float[] gridWidths = new float[columnCount];
            bool[] explicitCellWidthColumns = new bool[columnCount];
            var spanningWidths = new List<(int Column, int Span, float Width)>();
            var fixedCells = new List<FixedCellWidth>();

            var gridColumnWidths = table.GridColumnWidths;
            if (gridColumnWidths.Count > 0) {
                for (int i = 0; i < gridWidths.Length && i + skippedColumns < gridColumnWidths.Count; i++) {
                    gridWidths[i] = (float)gridColumnWidths[i + skippedColumns].ToPoints();
                    if (gridWidths[i] > 0f) {
                        widths[i] = gridWidths[i];
                    }
                }
            }

            bool isFixed = WordPdfConverterExtensions.HasNativeFixedColumns(table);
            float[]? storedGridWidths = gridColumnWidths.Count >= columnCount + skippedColumns && columnCount > 0 && gridWidths.All(width => width > 0F) &&
                GridRecordsCellWidths(table, rows, rowStartColumns, gridWidths) ? gridWidths : null;
            // A fixed table has exactly its own width, so the grid says how Word shared it.
            OfficeXmlNode tableWidth = table.PropertiesNode().WChild("tblW");
            IReadOnlyList<(WordTableCell Cell, int Column, int ColumnSpan)> hiddenCells = CollectHiddenCells(table, skippedColumns, columnCount);
            if (storedGridWidths != null && isFixed && hiddenCells.Count == 0 &&
                WordTableWidthNative.ResolveType(tableWidth) == "dxa" &&
                WordTableWidthNative.NumericValue(tableWidth) is int twips && Math.Abs(twips / 20D - gridWidths.Sum()) <= 1D)
                return new TableLayout(rows, gridWidths, rowStartColumns, rowTrailingColumns) { StoredGridWidths = storedGridWidths, SkippedColumns = skippedColumns };

            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                IReadOnlyList<WordTableCell> row = rows[rowIndex];
                int logicalColumn = rowStartColumns[rowIndex];
                if (isFixed) AddSkippedWidth(rowIndex, 0, rowStartColumns[rowIndex], "wBefore");
                for (int i = 0; i < row.Count && logicalColumn < widths.Length; i++) {
                    WordTableCell cell = row[i];
                    if (cell.HorizontalMerge == WordCellMerge.Continue) {
                        continue;
                    }

                    int columnSpan = System.Math.Max(1, cell.ColumnSpan);
                    float width = 0f;
                    bool hasExplicitCellWidth = false;
                    double? absoluteWidth = WordTableWidthNative.AbsoluteCellPoints(cell);
                    if (absoluteWidth.HasValue) {
                        width = (float)absoluteWidth.Value;
                        hasExplicitCellWidth = true;
                    } else if (WordTableWidthNative.PreservesCellGrid(cell)) {
                        for (int column = logicalColumn; column < logicalColumn + columnSpan && column < gridWidths.Length; column++)
                            width += gridWidths[column];
                        hasExplicitCellWidth = true;
                    }

                    foreach (WordTable nested in cell.DirectNestedTables) {
                        TableLayout nestedLayout = GetLayout(nested, depth + 1);
                        float nestedWidth = nestedLayout.Rows.Count == 0 ? 0F : nestedLayout.ColumnWidths.Sum();
                        if (nestedWidth > width) {
                            width = nestedWidth;
                        }
                    }

                    if (isFixed) {
                        // A percentage is a share of the whole table and settles by itself.
                        if (WordTableWidthNative.ResolveCellType(cell.PropertiesNode().WChild("tcW")) != "pct")
                            fixedCells.Add(new FixedCellWidth(logicalColumn, columnSpan, width, hasExplicitCellWidth));
                        logicalColumn += columnSpan;
                        continue;
                    }

                    if (width > 0f || hasExplicitCellWidth) {
                        if (columnSpan > 1) {
                            // A merged preference constrains the complete span.
                            // Resolve single-column preferences first so a wide
                            // merged cell cannot erase an unequal source grid.
                            spanningWidths.Add((logicalColumn, columnSpan, width));
                            logicalColumn += columnSpan;
                            continue;
                        }
                        float widthPerColumn = width / columnSpan;
                        for (int columnIndex = logicalColumn; columnIndex < logicalColumn + columnSpan && columnIndex < widths.Length; columnIndex++) {
                            if (hasExplicitCellWidth) {
                                if (!explicitCellWidthColumns[columnIndex] || widthPerColumn > widths[columnIndex]) {
                                    widths[columnIndex] = widthPerColumn;
                                }

                                explicitCellWidthColumns[columnIndex] = true;
                            } else if (!explicitCellWidthColumns[columnIndex] && widthPerColumn > widths[columnIndex]) {
                                widths[columnIndex] = widthPerColumn;
                            }
                        }
                    }

                    logicalColumn += columnSpan;
                }
                if (isFixed) AddSkippedWidth(rowIndex, logicalColumn, rowTrailingColumns[rowIndex], "wAfter");
            }

            if (isFixed) {
                foreach (var (cell, column, span) in hiddenCells)
                    if (WordTableWidthNative.AbsoluteCellPoints(cell) is { } points)
                        fixedCells.Add(new FixedCellWidth(column, span, (float)points, IsAuthored: true));
                return new TableLayout(rows, ResolveFixedColumns(fixedCells, gridWidths), rowStartColumns, rowTrailingColumns) { StoredGridWidths = storedGridWidths, SkippedColumns = skippedColumns, HiddenCells = hiddenCells };
            }

            // The room that a row of a fixed table leaves out before or after its cells counts like the width of a cell.
            void AddSkippedWidth(int row, int column, int span, string name) {
                if (span <= 0 || column >= widths.Length) return;
                OfficeXmlNode skipped = sourceRows[row].Node().WChild("trPr").WChild(name);
                if (WordTableWidthNative.ResolveType(skipped) == "dxa" && WordTableWidthNative.NumericValue(skipped) is > 0 and int twips)
                    fixedCells.Add(new FixedCellWidth(column, span, twips / 20F, IsAuthored: true));
            }

            for (int i = 0; i < widths.Length; i++) {
                if (widths[i] <= 0f && !explicitCellWidthColumns[i]) {
                    widths[i] = gridWidths[i];
                }
            }

            // A zero merged preference clears cached columns only where an
            // independent cell has not supplied its own absolute preference.
            foreach (var constraint in spanningWidths.Where(constraint => constraint.Width == 0F)) {
                int end = System.Math.Min(widths.Length, constraint.Column + constraint.Span);
                for (int column = constraint.Column; column < end; column++)
                    if (!explicitCellWidthColumns[column]) widths[column] = 0F;
            }

            foreach (var constraint in spanningWidths) {
                int end = System.Math.Min(widths.Length, constraint.Column + constraint.Span);
                float spanWidth = 0F;
                int missingColumns = 0;
                for (int column = constraint.Column; column < end; column++) {
                    spanWidth += widths[column];
                    if (widths[column] <= 0F) missingColumns++;
                }
                if (missingColumns > 0) {
                    float missingWidth = constraint.Width > spanWidth
                        ? (constraint.Width - spanWidth) / missingColumns
                        : constraint.Width / (end - constraint.Column);
                    for (int column = constraint.Column; column < end; column++)
                        if (widths[column] <= 0F) widths[column] = missingWidth;
                    spanWidth += missingWidth * missingColumns;
                }
                if (spanWidth >= constraint.Width) continue;
                for (int column = constraint.Column; column < end; column++) {
                    widths[column] = spanWidth > 0F
                        ? widths[column] * constraint.Width / spanWidth
                        : constraint.Width / (end - constraint.Column);
                }
            }

            return new TableLayout(rows, widths, rowStartColumns, rowTrailingColumns) { StoredGridWidths = storedGridWidths, SkippedColumns = skippedColumns, HiddenCells = hiddenCells };
        }

        /// <summary>The cells of the hidden rows that lie within the columns of the shown ones.</summary>
        private static List<(WordTableCell Cell, int Column, int ColumnSpan)> CollectHiddenCells(WordTable table, int skippedColumns, int columnCount) {
            var cells = new List<(WordTableCell Cell, int Column, int ColumnSpan)>();
            foreach (WordTableRow row in WordPdfConverterExtensions.GetNativeHiddenTableRows(table)) {
                int column = ToNonNegativeInt(WordXml.ParseInt32(row.Node().WChild("trPr").ChildVal("gridBefore"))) - skippedColumns;
                foreach (WordTableCell cell in row.Cells) {
                    if (cell.HorizontalMerge == WordCellMerge.Continue) continue;
                    int span = Math.Max(1, cell.ColumnSpan);
                    if (column >= 0 && column + span <= columnCount) cells.Add((cell, column, span));
                    column += span;
                }
            }
            return cells;
        }

        internal readonly record struct FixedCellWidth(int Column, int Span, float Width, bool IsAuthored);

        /// <summary>
        /// Settles the column edges of a fixed table from left to right. At each edge the widest cell that ends there counts,
        /// less the columns it already covers; an earlier column that no cell ends at takes nothing of its own.
        /// A cell without a width of its own counts with that of its columns in the stored grid.
        /// </summary>
        internal static float[] ResolveFixedColumns(List<FixedCellWidth> cells, float[] gridWidths) {
            var widths = new float[gridWidths.Length];
            ILookup<int, FixedCellWidth> ends = cells.ToLookup(cell => Math.Min(widths.Length, cell.Column + cell.Span) - 1);
            bool[] covered = new bool[widths.Length];
            foreach (FixedCellWidth cell in cells.Where(cell => cell.Span > 1))
                for (int column = cell.Column; column < Math.Min(widths.Length, cell.Column + cell.Span); column++) covered[column] = true;
            for (int column = 0; column < widths.Length; column++) {
                if (!ends[column].Any()) {
                    widths[column] = covered[column] ? 0F : gridWidths[column];
                    continue;
                }
                foreach (FixedCellWidth cell in ends[column]) {
                    float width = cell.IsAuthored ? cell.Width : Math.Max(cell.Width, gridWidths.Skip(cell.Column).Take(cell.Span).Sum());
                    widths[column] = Math.Max(widths[column], width - widths.Skip(cell.Column).Take(column - cell.Column).Sum());
                }
            }
            return widths;
        }

        /// <summary>
        /// Whether the stored grid is the layout that Word saved for these cell widths: either the cells ask for the
        /// grid's widths, or they ask for more than the whole table has and the grid records how Word shared the
        /// table between them. A program that changes cell widths without laying the table out leaves another grid,
        /// and Word fits such a table again from its cells.
        /// </summary>
        private static bool GridRecordsCellWidths(WordTable table, List<IReadOnlyList<WordTableCell>> rows, int[] rowStartColumns, float[] gridWidths) {
            const double tolerance = 1D;
            bool hasTableWidth = WordTableWidthNative.ResolveType(table.PropertiesNode().WChild("tblW")) is "dxa" or "pct";
            double gridTotal = gridWidths.Sum();
            var requested = new double[gridWidths.Length];
            bool agrees = true;
            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                int column = rowStartColumns[rowIndex];
                foreach (WordTableCell cell in rows[rowIndex]) {
                    if (cell.HorizontalMerge == WordCellMerge.Continue) continue;
                    int span = Math.Max(1, cell.ColumnSpan);
                    double gridWidth = gridWidths.Skip(column).Take(span).Sum();
                    OfficeXmlNode cellWidth = cell.PropertiesNode().WChild("tcW");
                    double? width = hasTableWidth && WordTableWidthNative.ResolveCellType(cellWidth) == "pct"
                        ? WordTableWidthNative.Percentage(cellWidth.WAttr("w")) * gridTotal
                        : WordTableWidthNative.AbsoluteCellPoints(cell);
                    if (!width.HasValue && WordTableWidthNative.PreservesCellGrid(cell)) width = gridWidth;
                    if (!width.HasValue) return false;
                    agrees &= Math.Abs(gridWidth - width.Value) <= tolerance * span;
                    if (span == 1 && column < requested.Length) requested[column] = Math.Max(requested[column], width.Value);
                    column += span;
                }
            }
            return agrees || requested.Sum() > gridTotal + tolerance;
        }

        /// <summary>
        /// Leaves out the columns before and after the cells of all rows. Word drops a column that rows only skip, so the
        /// first cells then start at the edge of the table. Returns how many went missing at the start.
        /// </summary>
        private static int RemoveUnusedColumns(List<IReadOnlyList<WordTableCell>> rows, int[] rowStartColumns, int[] rowTrailingColumns) {
            int first = int.MaxValue, end = 0;
            var ends = new int[rows.Count];
            for (int row = 0; row < rows.Count; row++) {
                long column = rowStartColumns[row];
                foreach (WordTableCell cell in rows[row])
                    if (cell.HorizontalMerge != WordCellMerge.Continue) column += Math.Max(1, cell.ColumnSpan);
                EnsureSupportedColumnCount(column);
                ends[row] = (int)column;
                if (column == rowStartColumns[row]) continue;
                first = Math.Min(first, rowStartColumns[row]);
                end = Math.Max(end, ends[row]);
            }
            if (end == 0) return 0;
            for (int row = 0; row < rows.Count; row++) {
                rowTrailingColumns[row] = Math.Min(rowTrailingColumns[row], Math.Max(0, end - ends[row]));
                rowStartColumns[row] = Math.Max(0, rowStartColumns[row] - first);
            }
            return first;
        }

        private static int ResolveColumnCount(WordTable table, List<IReadOnlyList<WordTableCell>> rows, int[] rowStartColumns, int[] rowTrailingColumns) {
            var gridColumnWidths = table.GridColumnWidths;
            // Word adds the columns its rows use beyond a grid that declares too few, and leaves out the ones that no row reaches.
            EnsureSupportedColumnCount(gridColumnWidths.Count);
            int columnCount = 0;
            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                IReadOnlyList<WordTableCell> row = rows[rowIndex];
                long rowColumns = (long)rowStartColumns[rowIndex] + rowTrailingColumns[rowIndex];
                EnsureSupportedColumnCount(rowColumns);
                foreach (WordTableCell cell in row) {
                    if (cell.HorizontalMerge == WordCellMerge.Continue) {
                        continue;
                    }

                    rowColumns += System.Math.Max(1, cell.ColumnSpan);
                    if (rowColumns > MaxTableGridColumns) {
                        throw new InvalidDataException($"The table grid exceeds the supported limit of {MaxTableGridColumns} columns.");
                    }
                }

                if (rowColumns > columnCount) {
                    columnCount = (int)rowColumns;
                }
            }

            return columnCount > 0 ? columnCount : gridColumnWidths.Count;
        }

        private static int[] ResolveRowGridOffsets(IReadOnlyList<WordTableRow> rows, bool before) {
            int[] offsets = new int[rows.Count];
            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                OfficeXmlNode properties = rows[rowIndex].Node().WChild("trPr");
                offsets[rowIndex] = ToNonNegativeInt(WordXml.ParseInt32(properties.ChildVal(before ? "gridBefore" : "gridAfter")));
            }

            return offsets;
        }

        private static int ToNonNegativeInt(int? value) {
            if (!value.HasValue || value.Value <= 0) {
                return 0;
            }

            EnsureSupportedColumnCount(value.Value);
            return value.Value;
        }

        private static void EnsureSupportedColumnCount(long columnCount) {
            if (columnCount > MaxTableGridColumns) {
                throw new InvalidDataException($"The table grid exceeds the supported limit of {MaxTableGridColumns} columns.");
            }
        }

    }
}
