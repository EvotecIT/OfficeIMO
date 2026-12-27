namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Width-bound table geometry shared by ordinary flow and retained note fragments.</summary>
        private sealed class PreparedTableGeometry {
            public PreparedTableGeometry(TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
                double[] widths, double width, double cornerRadius, Dictionary<int, PreparedCellFlow[]>? cellFlows = null,
                Dictionary<(int Row, int Column), PreparedCellFlow>? spanFlows = null) {
                Table = table; Style = style; Rows = rows; Widths = widths; Width = width; CornerRadius = cornerRadius;
                CellFlows = cellFlows ?? new(); SpanFlows = spanFlows ?? new();
            }
            public TableBlock Table { get; }
            public PdfTableStyle Style { get; }
            public PreparedFlowTableRows Rows { get; }
            public double[] Widths { get; }
            public int Columns => Widths.Length;
            public double Width { get; }
            public double CornerRadius { get; }
            public double Gap => GetTableCellSpacing(Style);
            public Dictionary<int, PreparedCellFlow[]> CellFlows { get; }
            /// <summary>The ordered blocks of merged cells, which the rows below their first one also hold.</summary>
            public Dictionary<(int Row, int Column), PreparedCellFlow> SpanFlows { get; }
        }

        /// <summary>An accepted physical row slice, including its measured box rather than an additive line estimate.</summary>
        private sealed class TableRowSlice {
            public TableRowSlice(int row, int startLine, int lineCount, double height, bool isHeader, bool repeated = false) {
                Row = row; StartLine = startLine; LineCount = lineCount; Height = height; IsHeader = isHeader; IsRepeatedHeader = repeated;
            }
            public int Row { get; }
            public int StartLine { get; }
            public int LineCount { get; }
            public double Height { get; }
            public bool IsHeader { get; }
            public bool IsRepeatedHeader { get; }
            public double GapAfter { get; set; }
            public Dictionary<(int Row, int Column), int>? CompletedSpans { get; set; }
            public Dictionary<int, NoteFlowFragment?>? CellFragments { get; set; }
            public bool CompletesCellRow { get; set; }
        }

        private PreparedTableGeometry PrepareTableGeometry(TableBlock table, PdfTableStyle style,
            double frameWidth, bool logicalTopBoundary = true, bool logicalBottomBoundary = true) {
            cancellationToken.ThrowIfCancellationRequested();
            MeasureCellDrawings(table);
            style = FitSetRowHeightsToPage(ResolveContainedTableWidth(style, frameWidth));
            int columns = GetTableColumnCount(table);
            ValidateFlowTable(table, style, columns);
            var columnLayout = ResolveTableColumnLayout(table, currentOpts, style, columns, frameWidth,
                GetTableBodyFontSize(style, currentOpts.DefaultFontSize.ToPoints()), style.HeaderRowCount,
                table.Rows.Count - style.FooterRowCount);
            double gap = GetTableCellSpacing(style);
            var rows = PrepareFlowTableRows(table, style, columns, columnLayout.Widths, gap, gap,
                style.HeaderRowCount, table.Rows.Count - style.FooterRowCount);
            var spanFlows = new Dictionary<(int Row, int Column), PreparedCellFlow>();
            var cellFlows = PrepareContainedTableCells(table, style, rows, columnLayout.Widths, gap, spanFlows);
            style = FitRowsToPage(style, rows.Heights);
            double radius = ResolveTableCornerRadius(style.CornerRadius.ToPoints(), columnLayout.Width,
                logicalTopBoundary ? rows.Heights[0] : double.PositiveInfinity,
                logicalBottomBoundary ? rows.Heights[rows.Heights.Length - 1] : double.PositiveInfinity,
                columnLayout.Widths[0], columnLayout.Widths[columnLayout.Widths.Length - 1]);
            return new PreparedTableGeometry(table, style, rows, columnLayout.Widths, columnLayout.Width, radius, cellFlows, spanFlows);
        }

        /// <summary>The style of a table that its position alone places, where the spacing of the text flow does not count.</summary>
        private static PdfTableStyle WithoutFlowSpacing(PdfTableStyle style) {
            if (style.SpacingBefore.ToPoints() <= 0D && style.SpacingAfter.ToPoints() <= 0D) return style;
            style = style.Clone();
            style.SpacingBefore = style.SpacingAfter = OfficeLength.Zero;
            return style;
        }

        /// <summary>The height a table's row can have on a page of its own. Floating tables may use the margins too.</summary>
        private double GetTablePageHeight(PdfTableStyle style) =>
            style.Position != null || isRunningContent ? currentOpts.PageHeight.ToPoints() : GetMaximumBlockContinuationHeight();

        private PdfTableStyle FitSetRowHeightsToPage(PdfTableStyle style, double? pageHeight = null) {
            if (!style.FitRowsToPage) return style;
            double limit = pageHeight ?? GetTablePageHeight(style);
            bool TooTall(OfficeLength? height) => height?.ToPoints() > limit;
            if (!TooTall(style.MinRowHeight) && style.RowMinHeights?.Any(TooTall) != true && style.FixedRowHeights?.Any(TooTall) != true) return style;
            OfficeLength? Fit(OfficeLength? height) => TooTall(height) ? OfficeLength.Points(limit) : height;
            style = style.Clone();
            style.MinRowHeight = Fit(style.MinRowHeight)!.Value;
            style.RowMinHeights = style.RowMinHeights?.Select(Fit).ToList();
            style.FixedRowHeights = style.FixedRowHeights?.Select(Fit).ToList();
            return style;
        }

        private PdfTableStyle FitRowsToPage(PdfTableStyle style, double[] heights, double? pageHeight = null) {
            if (!style.FitRowsToPage) return style;
            double limit = (pageHeight ?? GetTablePageHeight(style)) + .001D;
            bool StartsPage(int row) => heights[row] > limit &&
                (row < GetTableRepeatHeaderRowCount(style) || !GetTableRowAllowBreakAcrossPages(style, row));
            int repeated = GetTableRepeatHeaderRowCount(style);
            bool cutsHeaders = repeated > 0 && Enumerable.Range(0, repeated).Sum(row =>
                heights[row] + GetTableRowGapAfter(row, heights.Length, GetTableCellSpacing(style))) > limit;
            if (!cutsHeaders && !Enumerable.Range(0, heights.Length).Any(StartsPage)) return style;
            PdfTableStyle fitted = style.Clone();
            if (cutsHeaders) fitted.RepeatHeaderRowCount = 0;
            fitted.RowAllowBreakAcrossPages = heights.Select((_, row) =>
                (bool?)(StartsPage(row) || GetTableRowAllowBreakAcrossPages(style, row))).ToList();
            fitted.RowPageBreakBefore = heights.Select((_, row) => StartsPage(row) || GetTableRowPageBreakBefore(style, row)).ToList();
            return fitted;
        }
    }
}
