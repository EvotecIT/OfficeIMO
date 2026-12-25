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
            style = ResolveContainedTableWidth(style, frameWidth);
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
            double radius = ResolveTableCornerRadius(style.CornerRadius.ToPoints(), columnLayout.Width,
                logicalTopBoundary ? rows.Heights[0] : double.PositiveInfinity,
                logicalBottomBoundary ? rows.Heights[rows.Heights.Length - 1] : double.PositiveInfinity,
                columnLayout.Widths[0], columnLayout.Widths[columnLayout.Widths.Length - 1]);
            return new PreparedTableGeometry(table, style, rows, columnLayout.Widths, columnLayout.Width, radius, cellFlows, spanFlows);
        }
    }
}
