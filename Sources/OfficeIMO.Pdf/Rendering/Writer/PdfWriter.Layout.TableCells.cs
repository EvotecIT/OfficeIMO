using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static double GetTableBodyFontSize(PdfTableStyle style, double defaultFontSize) {
        return style.FontSize?.ToPoints() ?? defaultFontSize;
    }

    private static double GetTableLeading(PdfTableStyle style, double fontSize) {
        double multiplier = style.LineHeight ?? 1.4D;
        if (multiplier <= 0 || double.IsNaN(multiplier) || double.IsInfinity(multiplier)) {
            throw new ArgumentException("Table line height must be a positive finite value.");
        }

        return fontSize * multiplier;
    }

    private static double GetTableCellPaddingLeft(PdfTableStyle style) {
        return style.EffectiveCellPaddingLeft;
    }

    private static double GetTableCellPaddingRight(PdfTableStyle style) {
        return style.EffectiveCellPaddingRight;
    }

    private static double GetTableCellPaddingTop(PdfTableStyle style) {
        return style.EffectiveCellPaddingTop;
    }

    private static double GetTableCellPaddingBottom(PdfTableStyle style) {
        return style.EffectiveCellPaddingBottom;
    }

    private static PdfCellPadding? GetTableCellPaddingOverride(PdfTableStyle style, int rowIndex, int columnIndex) {
        if (style.CellPaddings != null &&
            style.CellPaddings.TryGetValue((rowIndex, columnIndex), out PdfCellPadding? padding)) {
            return padding;
        }

        return null;
    }

    private static double GetTableCellPaddingLeft(PdfTableStyle style, int rowIndex, int columnIndex) {
        double padding = GetTableCellPaddingOverride(style, rowIndex, columnIndex)?.Left?.ToPoints() ?? GetTableCellPaddingLeft(style);
        return Math.Max(padding, GetTablePairedBorderClearance(style, rowIndex, columnIndex, TableCellBorderEdge.Left));
    }

    private static double GetTableCellPaddingRight(PdfTableStyle style, int rowIndex, int columnIndex) {
        double padding = GetTableCellPaddingOverride(style, rowIndex, columnIndex)?.Right?.ToPoints() ?? GetTableCellPaddingRight(style);
        return Math.Max(padding, GetTablePairedBorderClearance(style, rowIndex, columnIndex, TableCellBorderEdge.Right));
    }

    private static double GetTableCellPaddingTop(PdfTableStyle style, int rowIndex, int columnIndex) {
        if (style.BreakRow == rowIndex) return style.BreakBorders!.TopPaddings[rowIndex];
        double padding = GetTableCellPaddingOverride(style, rowIndex, columnIndex)?.Top?.ToPoints() ?? GetTableCellPaddingTop(style);
        return Math.Max(padding, GetTablePairedBorderClearance(style, rowIndex, columnIndex, TableCellBorderEdge.Top));
    }

    private static double GetTableCellPaddingBottom(PdfTableStyle style, int rowIndex, int columnIndex) {
        double padding = GetTableCellPaddingOverride(style, rowIndex, columnIndex)?.Bottom?.ToPoints() ?? GetTableCellPaddingBottom(style);
        return Math.Max(padding, GetTablePairedBorderClearance(style, rowIndex, columnIndex, TableCellBorderEdge.Bottom));
    }

    private static double GetTableRowMaxPaddingTop(TableBlock table, PdfTableStyle style, int rowIndex, int columnCount) {
        double padding = GetTableCellPaddingTop(style);
        var cells = GetTableCellLayouts(table, rowIndex, columnCount);
        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
            TableCellLayout cell = cells[cellIndex];
            padding = Math.Max(padding, GetTableCellPaddingTop(style, rowIndex, cell.Column));
        }

        return padding;
    }

    private static double GetTableRowMaxPaddingBottom(TableBlock table, PdfTableStyle style, int rowIndex, int columnCount) {
        double padding = GetTableCellPaddingBottom(style);
        var cells = GetTableCellLayouts(table, rowIndex, columnCount);
        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
            TableCellLayout cell = cells[cellIndex];
            padding = Math.Max(padding, GetTableCellPaddingBottom(style, rowIndex, cell.Column));
        }

        return padding;
    }

    private static double GetTableCellSpacing(PdfTableStyle style) {
        double spacing = style.CellSpacing.ToPoints();
        if (spacing < 0 || double.IsNaN(spacing) || double.IsInfinity(spacing)) {
            throw new ArgumentException("Table cell spacing must be a non-negative finite value.");
        }

        return spacing;
    }

    private static OfficeAlignment GetTableCellAlignment(PdfTableStyle style, int rowIndex, int columnIndex, int columnSpan, string cellText) {
        if (style.CellAlignments != null &&
            style.CellAlignments.TryGetValue((rowIndex, columnIndex), out OfficeAlignment cellAlignment)) {
            return cellAlignment;
        }

        var alignment = OfficeAlignment.Left;
        int settingsColumn = style.GetSettingsColumn(columnIndex, columnSpan);
        if (style.Alignments != null && settingsColumn < style.Alignments.Count) {
            alignment = style.Alignments[settingsColumn];
        }

        if (style.RightAlignNumeric && LooksNumeric(cellText)) {
            return OfficeAlignment.Right;
        }

        return alignment;
    }

    // A header over a column of numbers aligns with its numbers. Body cells are already
    // right-aligned one by one; the header follows when every body value in its column is numeric.
    private static PdfTableStyle AlignNumericColumnHeaders(TableBlock table, PdfTableStyle style) {
        int headerRows = style.HeaderRowCount;
        if (!style.RightAlignNumeric || headerRows <= 0 || table.Cells.Count <= headerRows) return style;
        int footerStart = table.Cells.Count - style.FooterRowCount;
        int columns = table.ColumnCount;
        System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>? aligned = null;
        for (int column = 0; column < columns; column++) {
            // The rows are read in logical order; the style holds its columns in drawing order.
            int drawn = style.IsRightToLeft ? columns - 1 - column : column;
            if (style.Alignments != null && drawn < style.Alignments.Count && style.Alignments[drawn] != OfficeAlignment.Left) continue;
            bool sawNumber = false, numeric = true;
            for (int row = headerRows; row < footerStart && numeric; row++) {
                System.Collections.Generic.IReadOnlyList<PdfTableCell> cells = table.Cells[row];
                if (column >= cells.Count) continue;
                string text = cells[column].Text ?? string.Empty;
                if (text.Trim().Length == 0) continue;
                if (LooksNumeric(text)) sawNumber = true;
                else numeric = false;
            }
            if (!numeric || !sawNumber) continue;
            for (int row = 0; row < headerRows; row++) {
                foreach (TableCellLayout header in GetTableCellLayouts(table, row, columns)) {
                    if (style.GetSettingsColumn(header.Column, header.ColumnSpan) != drawn) continue;
                    if (style.CellAlignments?.ContainsKey((row, header.Column)) == true) break;
                    (aligned ??= new System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>())[(row, header.Column)] = OfficeAlignment.Right;
                    break;
                }
            }
        }
        if (aligned == null) return style;
        PdfTableStyle copy = style.Clone();
        var merged = copy.CellAlignments == null
            ? new System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>()
            : System.Linq.Enumerable.ToDictionary(copy.CellAlignments, entry => entry.Key, entry => entry.Value);
        foreach (var entry in aligned) merged[entry.Key] = entry.Value;
        copy.CellAlignments = merged;
        return copy;
    }

    private static OfficeTextVerticalAlignment GetTableCellVerticalAlignment(PdfTableStyle style, int rowIndex, int columnIndex, int columnSpan) {
        if (style.CellVerticalAlignments != null &&
            style.CellVerticalAlignments.TryGetValue((rowIndex, columnIndex), out OfficeTextVerticalAlignment cellAlignment)) {
            return cellAlignment;
        }

        int settingsColumn = style.GetSettingsColumn(columnIndex, columnSpan);
        if (style.VerticalAlignments != null && settingsColumn < style.VerticalAlignments.Count) {
            return style.VerticalAlignments[settingsColumn];
        }

        return OfficeTextVerticalAlignment.Top;
    }

    private static double GetTableRowMinHeight(PdfTableStyle style, int rowIndex) {
        if (style.RowMinHeights != null &&
            rowIndex < style.RowMinHeights.Count &&
            style.RowMinHeights[rowIndex].HasValue) {
            double height = style.RowMinHeights[rowIndex]!.Value.ToPoints();
            return style.BreakRow == rowIndex ? Math.Max(0D, height + style.BreakBorders!.MinimumHeightShifts[rowIndex]) : height;
        }

        return style.MinRowHeight.ToPoints();
    }

    private static double? GetTableRowFixedHeight(PdfTableStyle style, int rowIndex) {
        if (style.FixedRowHeights != null &&
            rowIndex < style.FixedRowHeights.Count &&
            style.FixedRowHeights[rowIndex].HasValue) {
            double height = style.FixedRowHeights[rowIndex]!.Value.ToPoints();
            return style.BreakRow == rowIndex ? Math.Max(.001D, height + style.BreakBorders!.FixedHeightShifts[rowIndex]) : height;
        }

        return null;
    }

    private static double ResolveTableRowHeight(PdfTableStyle style, int rowIndex, double requiredHeight) {
        double? fixedHeight = GetTableRowFixedHeight(style, rowIndex);
        return fixedHeight ?? System.Math.Max(requiredHeight, GetTableRowMinHeight(style, rowIndex));
    }

    /// <summary>Resolves a row's split override before the table default for layout and supported-profile admission.</summary>
    internal static bool GetTableRowAllowBreakAcrossPages(PdfTableStyle style, int rowIndex) {
        if (style.RowAllowBreakAcrossPages != null &&
            rowIndex < style.RowAllowBreakAcrossPages.Count &&
            style.RowAllowBreakAcrossPages[rowIndex].HasValue) {
            return style.RowAllowBreakAcrossPages[rowIndex]!.Value;
        }

        return style.AllowRowBreakAcrossPages;
    }

    private static bool IsTableRowKeptWithNext(PdfTableStyle style, int rowIndex) =>
        style.RowKeepWithNext is { } keeps && rowIndex >= 0 && rowIndex < keeps.Count && keeps[rowIndex];

    /// <summary>Whether the row starts on a new page.</summary>
    internal static bool GetTableRowPageBreakBefore(PdfTableStyle style, int rowIndex) =>
        style.RowPageBreakBefore is { } breaks && rowIndex >= 0 && rowIndex < breaks.Count && breaks[rowIndex];

    /// <summary>Whether a row after the first starts a new page, so the table can neither stay whole nor move whole.</summary>
    internal static bool TableSplitsAtRowPageBreak(PdfTableStyle style, int rowCount) =>
        GetTableRowsBeforePageBreak(style, 0, rowCount) < rowCount;

    /// <summary>
    /// Limits a whole-row group starting at <paramref name="start"/> to the rows before the next row that starts a new
    /// page, as that row ends the fragment whatever the group prefers.
    /// </summary>
    internal static int GetTableRowsBeforePageBreak(PdfTableStyle style, int start, int count) {
        if (style.RowPageBreakBefore == null) return count;
        for (int row = start + 1; row < start + count; row++)
            if (GetTableRowPageBreakBefore(style, row)) return row - start;
        return count;
    }

    private static int GetTableColumnCount(TableBlock table) => table.ColumnCount;

    private static void ValidateTableRoleRowCounts(PdfTableStyle style, int rowCount) {
        if (style.HeaderRowCount > rowCount) {
            throw new ArgumentException("Table header row count cannot exceed the table row count.");
        }

        int repeatHeaderRowCount = GetTableRepeatHeaderRowCount(style);
        if (repeatHeaderRowCount > style.HeaderRowCount) {
            throw new ArgumentException("Table repeating header row count cannot exceed the table header row count.");
        }

        if (style.FooterRowCount > rowCount) {
            throw new ArgumentException("Table footer row count cannot exceed the table row count.");
        }

        if (style.FooterRowCount > rowCount - style.HeaderRowCount) {
            throw new ArgumentException("Table header and footer row counts cannot exceed the table row count.");
        }
    }

    private static void ValidateTableCellStyleCoordinates(PdfTableStyle style, TableBlock table, int columnCount) {
        int rowCount = table.Rows.Count;
        if (style.CellFills != null) {
            foreach (var cellFill in style.CellFills) {
                if (cellFill.Key.Row < 0 || cellFill.Key.Column < 0) {
                    throw new ArgumentException("Table cell fill coordinates cannot be negative.");
                }

                ValidateTableCellStyleAnchor(table, columnCount, cellFill.Key.Row, cellFill.Key.Column, "Table cell fill coordinates must fit inside the table grid.");
            }
        }

        if (style.CellBorders != null) {
            foreach (var cellBorder in style.CellBorders) {
                if (cellBorder.Key.Row < 0 || cellBorder.Key.Column < 0) {
                    throw new ArgumentException("Table cell border coordinates cannot be negative.");
                }

                ValidateTableCellStyleAnchor(table, columnCount, cellBorder.Key.Row, cellBorder.Key.Column, "Table cell border coordinates must fit inside the table grid.");
            }
        }

        if (style.CellDataBars != null) {
            foreach (var cellDataBar in style.CellDataBars) {
                if (cellDataBar.Key.Row < 0 || cellDataBar.Key.Column < 0) {
                    throw new ArgumentException("Table cell data bar coordinates cannot be negative.");
                }

                ValidateTableCellStyleAnchor(table, columnCount, cellDataBar.Key.Row, cellDataBar.Key.Column, "Table cell data bar coordinates must fit inside the table grid.");
            }
        }

        if (style.CellIcons != null) {
            foreach (var cellIcon in style.CellIcons) {
                if (cellIcon.Key.Row < 0 || cellIcon.Key.Column < 0) {
                    throw new ArgumentException("Table cell icon coordinates cannot be negative.");
                }

                ValidateTableCellStyleAnchor(table, columnCount, cellIcon.Key.Row, cellIcon.Key.Column, "Table cell icon coordinates must fit inside the table grid.");
            }
        }

        if (style.CellPaddings != null) {
            foreach (var cellPadding in style.CellPaddings) {
                if (cellPadding.Key.Row < 0 || cellPadding.Key.Column < 0) {
                    throw new ArgumentException("Table cell padding coordinates cannot be negative.");
                }

                ValidateTableCellStyleAnchor(table, columnCount, cellPadding.Key.Row, cellPadding.Key.Column, "Table cell padding coordinates must fit inside the table grid.");
            }
        }

        if (style.CellAlignments != null) {
            foreach (var cellAlignment in style.CellAlignments) {
                if (cellAlignment.Key.Row < 0 || cellAlignment.Key.Column < 0) {
                    throw new ArgumentException("Table cell alignment coordinates cannot be negative.");
                }

                ValidateTableCellStyleAnchor(table, columnCount, cellAlignment.Key.Row, cellAlignment.Key.Column, "Table cell alignment coordinates must fit inside the table grid.");

                if (!IsValidPdfColumnAlign(cellAlignment.Value)) {
                    throw new ArgumentException("Table cell alignments must be Left, Center, or Right.");
                }
            }
        }

        if (style.CellVerticalAlignments != null) {
            foreach (var cellAlignment in style.CellVerticalAlignments) {
                if (cellAlignment.Key.Row < 0 || cellAlignment.Key.Column < 0) {
                    throw new ArgumentException("Table cell vertical alignment coordinates cannot be negative.");
                }

                ValidateTableCellStyleAnchor(table, columnCount, cellAlignment.Key.Row, cellAlignment.Key.Column, "Table cell vertical alignment coordinates must fit inside the table grid.");

                if (!IsValidPdfCellVerticalAlign(cellAlignment.Value)) {
                    throw new ArgumentException("Table cell vertical alignments must be defined PDF cell vertical alignment values.");
                }
            }
        }
    }

    private static void ValidateTableCellStyleCoordinates(PdfTableStyle style, int rowCount, int columnCount) {
        if (style.CellFills != null) {
            foreach (var cellFill in style.CellFills) {
                if (cellFill.Key.Row < 0 || cellFill.Key.Column < 0) {
                    throw new ArgumentException("Table cell fill coordinates cannot be negative.");
                }

                if (cellFill.Key.Row >= rowCount || cellFill.Key.Column >= columnCount) {
                    throw new ArgumentException("Table cell fill coordinates must fit inside the table grid.");
                }
            }
        }

        if (style.CellBorders != null) {
            foreach (var cellBorder in style.CellBorders) {
                if (cellBorder.Key.Row < 0 || cellBorder.Key.Column < 0) {
                    throw new ArgumentException("Table cell border coordinates cannot be negative.");
                }

                if (cellBorder.Key.Row >= rowCount || cellBorder.Key.Column >= columnCount) {
                    throw new ArgumentException("Table cell border coordinates must fit inside the table grid.");
                }
            }
        }

        if (style.CellDataBars != null) {
            foreach (var cellDataBar in style.CellDataBars) {
                if (cellDataBar.Key.Row < 0 || cellDataBar.Key.Column < 0) {
                    throw new ArgumentException("Table cell data bar coordinates cannot be negative.");
                }

                if (cellDataBar.Key.Row >= rowCount || cellDataBar.Key.Column >= columnCount) {
                    throw new ArgumentException("Table cell data bar coordinates must fit inside the table grid.");
                }
            }
        }

        if (style.CellIcons != null) {
            foreach (var cellIcon in style.CellIcons) {
                if (cellIcon.Key.Row < 0 || cellIcon.Key.Column < 0) {
                    throw new ArgumentException("Table cell icon coordinates cannot be negative.");
                }

                if (cellIcon.Key.Row >= rowCount || cellIcon.Key.Column >= columnCount) {
                    throw new ArgumentException("Table cell icon coordinates must fit inside the table grid.");
                }
            }
        }

        if (style.CellPaddings != null) {
            foreach (var cellPadding in style.CellPaddings) {
                if (cellPadding.Key.Row < 0 || cellPadding.Key.Column < 0) {
                    throw new ArgumentException("Table cell padding coordinates cannot be negative.");
                }

                if (cellPadding.Key.Row >= rowCount || cellPadding.Key.Column >= columnCount) {
                    throw new ArgumentException("Table cell padding coordinates must fit inside the table grid.");
                }
            }
        }

        if (style.CellAlignments != null) {
            foreach (var cellAlignment in style.CellAlignments) {
                if (cellAlignment.Key.Row < 0 || cellAlignment.Key.Column < 0) {
                    throw new ArgumentException("Table cell alignment coordinates cannot be negative.");
                }

                if (cellAlignment.Key.Row >= rowCount || cellAlignment.Key.Column >= columnCount) {
                    throw new ArgumentException("Table cell alignment coordinates must fit inside the table grid.");
                }

                if (!IsValidPdfColumnAlign(cellAlignment.Value)) {
                    throw new ArgumentException("Table cell alignments must be Left, Center, or Right.");
                }
            }
        }

        if (style.CellVerticalAlignments != null) {
            foreach (var cellAlignment in style.CellVerticalAlignments) {
                if (cellAlignment.Key.Row < 0 || cellAlignment.Key.Column < 0) {
                    throw new ArgumentException("Table cell vertical alignment coordinates cannot be negative.");
                }

                if (cellAlignment.Key.Row >= rowCount || cellAlignment.Key.Column >= columnCount) {
                    throw new ArgumentException("Table cell vertical alignment coordinates must fit inside the table grid.");
                }

                if (!IsValidPdfCellVerticalAlign(cellAlignment.Value)) {
                    throw new ArgumentException("Table cell vertical alignments must be defined PDF cell vertical alignment values.");
                }
            }
        }
    }

    private static void ValidateTableCellStyleAnchor(TableBlock table, int columnCount, int row, int column, string outOfRangeMessage) {
        if (row >= table.Rows.Count || column >= columnCount) {
            throw new ArgumentException(outOfRangeMessage);
        }
    }

    private static int GetTableRepeatHeaderRowCount(PdfTableStyle style) =>
        style.RepeatHeaderRowCount ?? style.HeaderRowCount;

    private static bool ShouldBreakBeforeFinalTableBodyRows(
        int rowIndex,
        int headerRowCount,
        int footerStartRowIndex,
        int minimumBodyRows,
        double firstRowHeight,
        double finalGroupHeight,
        double remainingHeight,
        double continuationHeaderHeight,
        double maxContentHeight,
        bool hasContentBeforeRow) {
        if (!hasContentBeforeRow ||
            minimumBodyRows <= 0 ||
            rowIndex < headerRowCount ||
            rowIndex >= footerStartRowIndex ||
            footerStartRowIndex - rowIndex != minimumBodyRows) {
            return false;
        }

        if (firstRowHeight > remainingHeight + 0.001 ||
            finalGroupHeight <= remainingHeight + 0.001) {
            return false;
        }

        return continuationHeaderHeight + finalGroupHeight <= maxContentHeight + 0.001;
    }

    private static void ValidateTableColumnStyleBounds(PdfTableStyle style, int columnCount) {
        if (style.BodyColumnFills != null) {
            for (int column = columnCount; column < style.BodyColumnFills.Count; column++) {
                if (style.BodyColumnFills[column] != null) {
                    throw new ArgumentException("Table body column fills must fit inside the table grid.");
                }
            }
        }

        if (style.Alignments != null && style.Alignments.Count > columnCount) {
            throw new ArgumentException("Table column alignments must fit inside the table grid.");
        }

        if (style.VerticalAlignments != null && style.VerticalAlignments.Count > columnCount) {
            throw new ArgumentException("Table vertical alignments must fit inside the table grid.");
        }

        ValidateOptionalColumnStyleBounds(style.ColumnWidths?.ConvertAll(static length => length?.ToPoints()), columnCount, "Table fixed column widths must fit inside the table grid.");
        ValidateOptionalColumnStyleBounds(style.ColumnMinWidths?.ConvertAll(static length => length?.ToPoints()), columnCount, "Table minimum column widths must fit inside the table grid.");
        ValidateOptionalColumnStyleBounds(style.ColumnMaxWidths?.ConvertAll(static length => length?.ToPoints()), columnCount, "Table maximum column widths must fit inside the table grid.");

        if (style.ColumnWidthWeights != null && style.ColumnWidthWeights.Count > columnCount) {
            throw new ArgumentException("Table column width weights must fit inside the table grid.");
        }
    }

    private static void ValidateOptionalColumnStyleBounds(System.Collections.Generic.List<double?>? values, int columnCount, string message) {
        if (values == null) {
            return;
        }

        for (int column = columnCount; column < values.Count; column++) {
            if (values[column].HasValue) {
                throw new ArgumentException(message);
            }
        }
    }

    private sealed class TableCellLayoutCache {
        public readonly int ColumnCount;
        public readonly System.Collections.Generic.List<TableCellLayout>[] ByRow;
        // The longest (clamped) row span in ByRow; 1 when no cell spans rows.
        public readonly int MaxRowSpan;

        public TableCellLayoutCache(int columnCount, System.Collections.Generic.List<TableCellLayout>[] byRow, int maxRowSpan) {
            ColumnCount = columnCount;
            ByRow = byRow;
            MaxRowSpan = maxRowSpan;
        }
    }

    // The cell-layout-by-row split is a pure function of (table, columnCount). GetTableCellLayouts is
    // called O(passes x rows) times per table (autofit, flow metrics, rendering), and each call re-walked
    // rows 0..rowIndex rebuilding the layout structs. Memoize the whole split per table so it is computed
    // once; every caller only reads the returned lists (verified), so the cached instances are shareable.
    // The cache is immutable and published with one reference write, so concurrent renders never see a
    // half-updated cache; each caller uses only the snapshot it read or built.
    private static TableCellLayoutCache GetTableCellLayoutCache(TableBlock table, int columnCount) {
        if (table.WriterCellLayouts is TableCellLayoutCache cached && cached.ColumnCount == columnCount) {
            return cached;
        }

        System.Collections.Generic.List<TableCellLayout>[] byRow = GetTableCellLayoutsByRow(table, columnCount);
        int maxRowSpan = 1;
        foreach (var rowLayouts in byRow) {
            foreach (var layout in rowLayouts) {
                maxRowSpan = System.Math.Max(maxRowSpan, layout.RowSpan);
            }
        }

        var cache = new TableCellLayoutCache(columnCount, byRow, maxRowSpan);
        table.WriterCellLayouts = cache;
        return cache;
    }

    private static System.Collections.Generic.List<TableCellLayout> GetTableCellLayouts(TableBlock table, int rowIndex, int columnCount) {
        if (rowIndex < 0 || rowIndex >= table.Cells.Count) {
            return new System.Collections.Generic.List<TableCellLayout>();
        }

        return GetTableCellLayoutCache(table, columnCount).ByRow[rowIndex];
    }

    // How many rows back a cell can start and still reach a given row: a row-span scan only has to look
    // that far, not back to row 0, which made the per-row span checks O(rows^2) on long tables.
    private static int GetTableMaxRowSpan(TableBlock table, int columnCount) {
        if (table.Cells.Count == 0) {
            return 1;
        }

        return GetTableCellLayoutCache(table, columnCount).MaxRowSpan;
    }

    private static bool AnchorsDrawings(PdfTableCell cell) => cell.Paragraphs.Any(paragraph => paragraph.AnchoredCanvas != null) ||
        cell.Blocks.Any(block => block is RichParagraphBlock { Style.AnchoredCanvas: not null });

    private static System.Collections.Generic.List<TableCellLayout>[] GetTableCellLayoutsByRow(TableBlock table, int columnCount) {
        var layouts = new System.Collections.Generic.List<TableCellLayout>[table.Cells.Count];
        var activeRowSpans = new int[columnCount];
        bool rightToLeft = table.IsRightToLeft;
        for (int currentRow = 0; currentRow < table.Cells.Count; currentRow++) {
            var row = table.Cells[currentRow];
            var rowLayouts = new System.Collections.Generic.List<TableCellLayout>(System.Math.Min(row.Count, columnCount));
            layouts[currentRow] = rowLayouts;
            int column = 0;
            for (int cellIndex = 0; cellIndex < row.Count && column < columnCount; cellIndex++) {
                while (column < columnCount && activeRowSpans[column] > 0) {
                    column++;
                }

                if (column >= columnCount) {
                    break;
                }

                PdfTableCell cell = row[cellIndex];
                int columnSpan = System.Math.Min(cell.ColumnSpan, columnCount - column);
                int rowSpan = System.Math.Min(cell.RowSpan, table.Cells.Count - currentRow);
                var runs = ProjectTableCellInlineImages(cell.Runs, cell.TextRotation);
                var paragraphs = ProjectTableCellInlineImageParagraphs(cell.Paragraphs, cell.TextRotation);
                rowLayouts.Add(new TableCellLayout(rightToLeft ? columnCount - column - columnSpan : column, columnSpan, rowSpan, cell.Text, runs, paragraphs, cell.LinkUri, cell.LinkDestinationName, cell.LinkContents, cell.NamedDestinationName, cell.CheckBoxes, cell.FormFields, cell.Images, cell.NoWrap, cell.Viewport, cell.TextRotation) {
                    OrientedRowTextHeight = cell.OrientedRowTextHeight, ShrinkTextToFit = cell.ShrinkTextToFit,
                    Blocks = cell.Blocks, SuppressEmptyLine = cell.SuppressEmptyLine, IsGridFiller = cell.IsGridFiller,
                    AnchorOutsets = AnchorsDrawings(cell) ? GetTableCellAnchorOutsets(table.Style, currentRow, rightToLeft ? columnCount - column - columnSpan : column) : default
                });
                for (int c = column; c < column + columnSpan; c++) {
                    activeRowSpans[c] = System.Math.Max(activeRowSpans[c], rowSpan);
                }

                column += columnSpan;
            }

            // Layout and painting read cells from left to right.
            if (rightToLeft) rowLayouts.Reverse();

            for (int c = 0; c < activeRowSpans.Length; c++) {
                if (activeRowSpans[c] > 0) {
                    activeRowSpans[c]--;
                }
            }
        }

        return layouts;
    }

    private static double GetTableCellWidth(double[] columnWidths, int column, int columnSpan, double columnGap) {
        double width = 0D;
        int lastColumn = System.Math.Min(columnWidths.Length, column + columnSpan);
        for (int index = column; index < lastColumn; index++) {
            width += columnWidths[index];
            if (index > column) {
                width += columnGap;
            }
        }

        return width;
    }

    private static double GetTableCellHeight(double[] rowHeights, int row, int rowSpan, double rowGap = 0D) {
        double height = 0D;
        int lastRow = System.Math.Min(rowHeights.Length, row + rowSpan);
        for (int index = row; index < lastRow; index++) {
            height += rowHeights[index];
            if (index > row) {
                height += rowGap;
            }
        }

        return height;
    }

    private static double GetTableRowGapAfter(int rowIndex, int rowCount, double rowGap) =>
        rowIndex < rowCount - 1 ? rowGap : 0D;

    private static double GetTableRowsHeight(double[] rowHeights, int startRow, int rowCount, double rowGap) {
        double height = 0D;
        int lastRow = System.Math.Min(rowHeights.Length, startRow + rowCount);
        for (int rowIndex = startRow; rowIndex < lastRow; rowIndex++) {
            height += rowHeights[rowIndex] + GetTableRowGapAfter(rowIndex, rowHeights.Length, rowGap);
        }

        return height;
    }

    private static (double Width, double Height) ResolveTableCellImageBox(PdfTableCellImage image, double innerWidth) {
        if (image.Style?.ScaleDownToFit != true || innerWidth <= 0D) {
            return (image.Width.ToPoints(), image.Height.ToPoints());
        }

        double scale = Math.Min(1D, innerWidth / image.Width.ToPoints());
        if (scale <= 0D || double.IsNaN(scale) || double.IsInfinity(scale)) {
            return (image.Width.ToPoints(), image.Height.ToPoints());
        }

        return (image.Width.ToPoints() * scale, image.Height.ToPoints() * scale);
    }

    private static double MeasureTableCellObjectStackHeight(TableCellLayout cell, double innerWidth) {
        if (cell.Images.Count == 0 && cell.CheckBoxes.Count == 0 && cell.FormFields.Count == 0) {
            return 0D;
        }

        double height = 0D;
        int objectCount = 0;
        for (int index = 0; index < cell.Images.Count; index++) {
            if (objectCount > 0) {
                height += TableCellCheckBoxGap;
            }

            height += ResolveTableCellImageBox(cell.Images[index], innerWidth).Height;
            objectCount++;
        }

        for (int index = 0; index < cell.CheckBoxes.Count; index++) {
            if (objectCount > 0) {
                height += TableCellCheckBoxGap;
            }

            height += cell.CheckBoxes[index].Size.ToPoints();
            objectCount++;
        }

        for (int index = 0; index < cell.FormFields.Count; index++) {
            if (objectCount > 0) {
                height += TableCellCheckBoxGap;
            }

            height += cell.FormFields[index].Height.ToPoints();
            objectCount++;
        }

        return height;
    }

    private static double MeasureTableCellContentHeight(TableCellLayout cell, TableCellTextLayout layout, int startLine, int lineCount, double fallbackLeading, double innerWidth) =>
        MeasureTableCellContentHeight(cell, layout, startLine, lineCount, fallbackLeading, innerWidth, includeObjects: true);

    private static double MeasureTableCellContentHeight(TableCellLayout cell, TableCellTextLayout layout, int startLine, int lineCount, double fallbackLeading, double innerWidth, bool includeObjects) {
        double textHeight = !cell.SuppressEmptyLine && cell.TextRotation != 0 && cell.OrientedRowTextHeight.HasValue
            ? cell.OrientedRowTextHeight.Value
            : MeasureTableCellTextHeight(layout, startLine, cell.TextRotation == 0 ? lineCount : Math.Min(1, lineCount), fallbackLeading);
        if (!includeObjects) {
            return textHeight;
        }

        double objectStackHeight = MeasureTableCellObjectStackHeight(cell, innerWidth);
        if (objectStackHeight <= 0D) {
            return textHeight;
        }

        if (CanRenderTableCellCheckBoxInline(cell, layout, startLine, lineCount)) {
            return System.Math.Max(textHeight, cell.CheckBoxes[0].Size.ToPoints());
        }

        if (string.IsNullOrEmpty(cell.Text)) {
            return objectStackHeight;
        }

        return textHeight + TableCellCheckBoxGap + objectStackHeight;
    }

    private static double MeasureTableCellObjectWidth(TableCellLayout cell) {
        double width = 0D;
        for (int index = 0; index < cell.Images.Count; index++) {
            PdfTableCellImage image = cell.Images[index];
            width = System.Math.Max(width, image.Style?.ScaleDownToFit == true ? 1D : image.Width.ToPoints());
        }

        for (int index = 0; index < cell.CheckBoxes.Count; index++) {
            width = System.Math.Max(width, cell.CheckBoxes[index].Size.ToPoints());
        }

        for (int index = 0; index < cell.FormFields.Count; index++) {
            width = System.Math.Max(width, cell.FormFields[index].Width.ToPoints());
        }

        return width;
    }

    private static void ValidateTableCellTextWidths(TableBlock table, PdfTableStyle style, int columnCount, double[] columnWidths, double columnGap) {
        for (int rowIndex = 0; rowIndex < table.Cells.Count; rowIndex++) {
            var cells = GetTableCellLayouts(table, rowIndex, columnCount);
            for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                TableCellLayout cell = cells[cellIndex];
                double cellWidth = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap);
                double padLeft = GetTableCellPaddingLeft(style, rowIndex, cell.Column);
                double padRight = GetTableCellPaddingRight(style, rowIndex, cell.Column);
                // Left-out grid columns hold no text, so they can have any width.
                if (cellWidth - padLeft - padRight <= 0.001 && (style.DropPaddingInNarrowColumns || cell.IsGridFiller)) {
                    var paddings = style.EditableCellPaddings;
                    if (!paddings.TryGetValue((rowIndex, cell.Column), out PdfCellPadding? padding)) padding = new PdfCellPadding();
                    padding.Left = global::OfficeIMO.OfficeLength.Zero;
                    padding.Right = global::OfficeIMO.OfficeLength.Zero;
                    paddings[(rowIndex, cell.Column)] = padding;
                    padLeft = GetTableCellPaddingLeft(style, rowIndex, cell.Column);
                    padRight = GetTableCellPaddingRight(style, rowIndex, cell.Column);
                    if (cellWidth - padLeft - padRight <= 0.001) {
                        (style.CellsNarrowerThanBorders ??= new System.Collections.Generic.HashSet<(int Row, int Column)>()).Add((rowIndex, cell.Column));
                        padLeft = padRight = 0D;
                    }
                }
                if (cellWidth - padLeft - padRight <= 0.001 && !cell.IsGridFiller) {
                    throw new ArgumentException("Table horizontal cell padding must leave a positive text width.");
                }
            }
        }
    }

    private static void ValidateTableRowStyleBounds(PdfTableStyle style, int rowCount) {
        if (style.RowMinHeights != null) {
            for (int row = rowCount; row < style.RowMinHeights.Count; row++) {
                if (style.RowMinHeights[row].HasValue) {
                    throw new ArgumentException("Table row minimum heights must fit inside the table grid.");
                }
            }
        }

        if (style.FixedRowHeights != null) {
            for (int row = rowCount; row < style.FixedRowHeights.Count; row++) {
                if (style.FixedRowHeights[row].HasValue) {
                    throw new ArgumentException("Table fixed row heights must fit inside the table grid.");
                }
            }
        }

        if (style.RowAllowBreakAcrossPages != null) {
            for (int row = rowCount; row < style.RowAllowBreakAcrossPages.Count; row++) {
                if (style.RowAllowBreakAcrossPages[row].HasValue) {
                    throw new ArgumentException("Table row break policies must fit inside the table grid.");
                }
            }
        }

        if (style.RowPageBreakBefore != null) {
            for (int row = rowCount; row < style.RowPageBreakBefore.Count; row++) {
                if (style.RowPageBreakBefore[row]) {
                    throw new ArgumentException("Table row page breaks must fit inside the table grid.");
                }
            }
        }
    }

    private static void ApplyTableRowSpanHeights(TableBlock table, PdfTableStyle style, int columnCount, double[] columnWidths, TableCellTextLayout[][] rowLines, double[] rowHeights, double[] rowLeadings, double columnGap, double rowGap,
        Func<int, TableCellLayout, double?>? orderedContentHeight = null) {
        var spans = new System.Collections.Generic.List<(int Row, int Count, TableCellLayout Cell)>();
        for (int rowIndex = 0; rowIndex < table.Cells.Count; rowIndex++) {
            foreach (TableCellLayout cell in GetTableCellLayouts(table, rowIndex, columnCount)) {
                int rowSpan = System.Math.Min(cell.RowSpan, rowHeights.Length - rowIndex);
                if (rowSpan > 1 && cell.Viewport == null) spans.Add((rowIndex, rowSpan, cell));
            }
        }

        // A span that grows only its last row needs the final height of the rows above first.
        foreach ((int rowIndex, int rowSpan, TableCellLayout cell) in style.GrowLastSpannedRow ? spans.OrderBy(span => span.Row + span.Count) : spans.AsEnumerable()) {
            TableCellTextLayout lines = rowLines[rowIndex][cell.Column];
            double cellWidth = GetTableCellWidth(columnWidths, cell.Column, cell.ColumnSpan, columnGap);
            double innerWidth = Math.Max(1D, GetTableCellContentWidth(cell, cellWidth) - GetTableCellPaddingLeft(style, rowIndex, cell.Column) - GetTableCellPaddingRight(style, rowIndex, cell.Column));
            double requiredHeight = ((cell.Blocks.Count > 0 ? orderedContentHeight?.Invoke(rowIndex, cell) : null) ??
                MeasureTableCellContentHeight(cell, lines, 0, lines.LineCount, rowLeadings[rowIndex], innerWidth)) +
                GetTableCellPaddingTop(style, rowIndex, cell.Column) +
                GetTableCellPaddingBottom(style, rowIndex, cell.Column);
            double currentHeight = GetTableCellHeight(rowHeights, rowIndex, rowSpan, rowGap);
            if (requiredHeight <= currentHeight + 0.001) {
                continue;
            }

            // A last row of exact height cuts the merged text as it cuts its own; no other row grows for it.
            if (style.GrowLastSpannedRow && GetTableRowFixedHeight(style, rowIndex + rowSpan - 1).HasValue) continue;

            var flexibleRows = new System.Collections.Generic.List<int>(rowSpan);
            for (int spanRow = rowIndex; spanRow < rowIndex + rowSpan; spanRow++) {
                if (!GetTableRowFixedHeight(style, spanRow).HasValue) {
                    flexibleRows.Add(spanRow);
                }
            }

            if (flexibleRows.Count == 0) {
                continue;
            }

            if (style.GrowLastSpannedRow) flexibleRows.RemoveRange(0, flexibleRows.Count - 1);
            double extraPerRow = (requiredHeight - currentHeight) / flexibleRows.Count;
            foreach (int spanRow in flexibleRows) {
                rowHeights[spanRow] += extraPerRow;
            }
        }
    }

    private static void ValidateTableRowSpansWithinRoleBoundaries(TableBlock table, int columnCount, int headerRowCount, int footerStartRowIndex) {
        for (int rowIndex = 0; rowIndex < table.Cells.Count; rowIndex++) {
            var cells = GetTableCellLayouts(table, rowIndex, columnCount);
            for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                TableCellLayout cell = cells[cellIndex];
                if (cell.RowSpan <= 1) {
                    continue;
                }

                int lastRowExclusive = rowIndex + cell.RowSpan;
                if (rowIndex < headerRowCount && lastRowExclusive > headerRowCount) {
                    throw new ArgumentException("Table cell row span cannot cross the table header boundary.");
                }

                if (rowIndex < footerStartRowIndex && lastRowExclusive > footerStartRowIndex) {
                    throw new ArgumentException("Table cell row span cannot cross the table footer boundary.");
                }
            }
        }
    }

    private static bool TryGetTableCellLayoutAtColumn(System.Collections.Generic.List<TableCellLayout> cells, int column, out TableCellLayout layout) {
        for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
            if (cells[cellIndex].Column == column) {
                layout = cells[cellIndex];
                return true;
            }
        }

        layout = null!;
        return false;
    }

    private static bool IsTableBoundaryInsideSpannedCell(TableBlock table, int rowIndex, int boundaryColumn, int columnCount) {
        if (rowIndex < 0 || rowIndex >= table.Cells.Count || boundaryColumn < 0 || boundaryColumn >= columnCount - 1) {
            return false;
        }

        for (int sourceRowIndex = System.Math.Max(0, rowIndex - GetTableMaxRowSpan(table, columnCount) + 1); sourceRowIndex <= rowIndex; sourceRowIndex++) {
            var cells = GetTableCellLayouts(table, sourceRowIndex, columnCount);
            for (int i = 0; i < cells.Count; i++) {
                TableCellLayout cell = cells[i];
                if (sourceRowIndex + cell.RowSpan <= rowIndex) {
                    continue;
                }

                if (cell.Column <= boundaryColumn && boundaryColumn < cell.Column + cell.ColumnSpan - 1) {
                    return true;
                }
            }
        }

        return false;
    }

}
