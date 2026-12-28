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
            int columnCount = ResolveColumnCount(table, rows, rowStartColumns, rowTrailingColumns);
            EnsureSupportedColumnCount(columnCount);
            float[] widths = new float[columnCount];
            float[] gridWidths = new float[columnCount];
            bool[] explicitCellWidthColumns = new bool[columnCount];
            var spanningWidths = new List<(int Column, int Span, float Width)>();

            var gridColumnWidths = table.GridColumnWidths;
            if (gridColumnWidths.Count > 0) {
                for (int i = 0; i < gridWidths.Length && i < gridColumnWidths.Count; i++) {
                    gridWidths[i] = (float)gridColumnWidths[i].ToPoints();
                    if (gridWidths[i] > 0f) {
                        widths[i] = gridWidths[i];
                    }
                }
            }

            bool trackedWidth = HasTrackedTableWidth(table);
            bool fitsAgain = trackedWidth && FitsColumnsDespiteTrackedWidth(table);
            if (trackedWidth && !fitsAgain) {
                // The grid of a changed table holds the column edges from before and after the change together.
                // Word uses it while it is wider than the table, and otherwise fits the current cell widths again.
                float[]? finalWidths = AbsoluteTableWidth(table) is double width && gridWidths.Sum() > width + 1D
                    ? gridWidths : ResolveColumnsFromCells(table, rows, rowStartColumns, columnCount);
                if (finalWidths?.All(columnWidth => columnWidth > 0F) == true)
                    return new TableLayout(rows, finalWidths, rowStartColumns, rowTrailingColumns) {
                        StoredGridWidths = finalWidths, StoredWidthsAreFinal = true
                    };
            }

            // Until a tracked change of the columns is accepted or rejected, Word keeps the grid it saved.
            if (!fitsAgain && HasTrackedGrid(table) && gridColumnWidths.Count == columnCount && columnCount > 0 && gridWidths.All(width => width > 0F))
                return new TableLayout(rows, gridWidths, rowStartColumns, rowTrailingColumns) {
                    StoredGridWidths = gridWidths, StoredWidthsAreFinal = true
                };

            float[]? storedGridWidths = gridColumnWidths.Count == columnCount && columnCount > 0 && gridWidths.All(width => width > 0F) &&
                GridRecordsCellWidths(table, rows, rowStartColumns, gridWidths) ? gridWidths : null;
            // A fixed table has exactly its own width, so the grid says how Word shared it.
            OfficeXmlNode tableWidth = table.PropertiesNode().WChild("tblW");
            if (storedGridWidths != null && table.PropertiesNode().WChild("tblLayout").WAttr("type") == "fixed" &&
                WordTableWidthNative.ResolveType(tableWidth) == "dxa" &&
                WordTableWidthNative.NumericValue(tableWidth) is int twips && Math.Abs(twips / 20D - gridWidths.Sum()) <= 1D)
                return new TableLayout(rows, gridWidths, rowStartColumns, rowTrailingColumns) { StoredGridWidths = storedGridWidths };

            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                IReadOnlyList<WordTableCell> row = rows[rowIndex];
                int logicalColumn = rowStartColumns[rowIndex];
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

            return new TableLayout(rows, widths, rowStartColumns, rowTrailingColumns) { StoredGridWidths = storedGridWidths };
        }

        private static bool HasTrackedGrid(WordTable table) =>
            table.Node().WChild("tblGrid").WChild("tblGridChange").Exists;

        /// <summary>
        /// Whether Word fits the columns of a table with a tracked width change as it does without one. It does for an
        /// automatic table that was automatic before the change too, and for one with deleted rows, which still take part.
        /// </summary>
        private static bool FitsColumnsDespiteTrackedWidth(WordTable table) {
            OfficeXmlNode properties = table.PropertiesNode();
            if (properties.WChild("tblLayout").WAttr("type") == "fixed" || WordTableWidthNative.ResolveType(properties.WChild("tblW")) != "auto") return false;
            return properties.WChild("tblPrChange").WChild("tblPr").WChild("tblLayout").WAttr("type") != "fixed" ||
                WordPdfConverterExtensions.GetNativeVisibleTableRows(table).Any(row => !row.Node().WChild("trPr").WChild("del").IsNone);
        }

        private static bool HasTrackedTableWidth(WordTable table) {
            OfficeXmlNode properties = table.PropertiesNode();
            OfficeXmlNode previousWidth = properties.WChild("tblPrChange").WChild("tblPr").WChild("tblW");
            if (properties.WChild("tblLayout").WAttr("type") == "fixed" || !previousWidth.Exists) return false;
            OfficeXmlNode width = properties.WChild("tblW");
            string? type = WordTableWidthNative.ResolveType(width);
            return type != WordTableWidthNative.ResolveType(previousWidth) ||
                type != "auto" && WordTableWidthNative.NumericValue(width) != WordTableWidthNative.NumericValue(previousWidth);
        }

        private static double? AbsoluteTableWidth(WordTable table) {
            OfficeXmlNode width = table.PropertiesNode().WChild("tblW");
            return WordTableWidthNative.ResolveType(width) == "dxa" ? WordTableWidthNative.NumericValue(width) / 20D : null;
        }

        /// <summary>
        /// The columns that give every cell its own width, without the stored grid. Returns null when a cell has no
        /// absolute width or the columns do not add up to the table's width.
        /// </summary>
        private static float[]? ResolveColumnsFromCells(WordTable table, List<IReadOnlyList<WordTableCell>> rows, int[] rowStartColumns, int columnCount) {
            const float emptyColumn = .05F;
            const double maximumTableWidth = 22D * 72D;
            if (WordTableWidthNative.ResolveType(table.PropertiesNode().WChild("tblW")) == "pct") return null;
            var cells = new List<(int Column, int Span, float Width)>();
            for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                int column = rowStartColumns[rowIndex];
                foreach (WordTableCell cell in rows[rowIndex]) {
                    if (cell.HorizontalMerge == WordCellMerge.Continue) continue;
                    if (!(WordTableWidthNative.AbsoluteCellPoints(cell) is double width)) return null;
                    int span = Math.Max(1, cell.ColumnSpan);
                    cells.Add((column, span, (float)width));
                    column += span;
                }
            }
            // Single columns settle first; a merged cell then gives the columns that have no width yet the rest of its own.
            var widths = new float[columnCount];
            foreach (var cell in cells.OrderBy(cell => cell.Span)) {
                if (cell.Span == 1) {
                    widths[cell.Column] = Math.Max(widths[cell.Column], cell.Width);
                    continue;
                }
                var open = Enumerable.Range(cell.Column, cell.Span).Where(column => widths[column] <= 0F).ToList();
                float rest = cell.Width - Enumerable.Range(cell.Column, cell.Span).Sum(column => widths[column]);
                foreach (int column in open) widths[column] = Math.Max(emptyColumn, rest / open.Count);
            }
            for (int column = 0; column < columnCount; column++) if (widths[column] <= 0F) widths[column] = emptyColumn;
            double total = widths.Sum();
            return total > maximumTableWidth || AbsoluteTableWidth(table) is double tableWidth && Math.Abs(total - tableWidth) > columnCount
                ? null : widths;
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

        private static int ResolveColumnCount(WordTable table, List<IReadOnlyList<WordTableCell>> rows, int[] rowStartColumns, int[] rowTrailingColumns) {
            var gridColumnWidths = table.GridColumnWidths;
            // Word adds the columns its rows use beyond a grid that declares too few.
            EnsureSupportedColumnCount(gridColumnWidths.Count);
            int columnCount = gridColumnWidths.Count;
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

            return columnCount;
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
