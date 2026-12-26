namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>The ordered blocks of a merged cell with the position up to which earlier frames hold them.</summary>
        private sealed class OrderedSpanContent : TableSpanContent {
            public OrderedSpanContent(PreparedCellFlow flow, CellFlowCursor cursor, double remainingHeight) {
                Flow = flow; Cursor = cursor; RemainingHeight = remainingHeight; HasRemaining = cursor.Unit < flow.Units.Count;
            }
            public PreparedCellFlow Flow { get; }
            public CellFlowCursor Cursor { get; private set; }
            public void MoveTo(CellFlowCursor cursor, double remainingHeight) {
                Cursor = cursor; RemainingHeight = remainingHeight; HasRemaining = cursor.Unit < Flow.Units.Count;
            }
            public override TableSpanContent Clone() => new OrderedSpanContent(Flow, Cursor, RemainingHeight);
        }

        private static TableSpanFlow CreateTableSpanFlow(PreparedTableGeometry geometry) =>
            new(geometry.Table, geometry.Style, geometry.Columns, geometry.Style.HeaderRowCount,
                geometry.Table.Rows.Count - geometry.Style.FooterRowCount, (row, cell) =>
                    geometry.SpanFlows.TryGetValue((row, cell.Column), out PreparedCellFlow? flow)
                        ? new OrderedSpanContent(flow, default, MeasureFootnoteUnits(flow.Units)) : null);

        /// <summary>
        /// Fits the next blocks of a merged cell into its part of this frame. A last row of exact height cuts what does
        /// not fit, as it does for other cells.
        /// </summary>
        private NoteFlowFragment? FitTableSpanContent(PdfTableStyle style, TableSpanCellFlow span, double height,
            double fullHeight, bool completesRows) {
            var content = (OrderedSpanContent)span.Content!;
            if (!content.HasRemaining) return null;
            double padding = GetTableCellPaddingTop(style, span.Row, span.Cell.Column) + GetTableCellPaddingBottom(style, span.Row, span.Cell.Column);
            foreach (FootnoteUnit unit in content.Flow.Units) unit.MaximumKeepHeight = Math.Max(0D, fullHeight - padding);
            double available = completesRows && EndsInExactHeight(style, span)
                ? double.PositiveInfinity : Math.Max(0D, height - padding);
            return FitNoteFlowUnits(content.Flow.Units, content.Cursor.Unit, content.Cursor.Table, available,
                clipTrailingSpacing: false, relaxOversizedParagraphKeeps: true);
        }

        private static bool EndsInExactHeight(PdfTableStyle style, TableSpanCellFlow span) => GetTableRowFixedHeight(style, span.EndRow - 1).HasValue;

        /// <summary>Moves a merged cell past the blocks this frame holds and returns whether none are left.</summary>
        private bool AdvanceTableSpanContent(TableSpanCellFlow span, NoteFlowFragment? fragment) {
            var content = (OrderedSpanContent)span.Content!;
            if (fragment != null) {
                var next = new CellFlowCursor(fragment.NextStart, fragment.NextTable);
                content.MoveTo(next, next.Unit >= content.Flow.Units.Count ? 0D : FitNoteFlowUnits(content.Flow.Units, next.Unit, next.Table,
                    double.PositiveInfinity, clipTrailingSpacing: false, relaxOversizedParagraphKeeps: true)?.Height ?? 0D);
            }
            return !content.HasRemaining;
        }

        /// <summary>Paints the blocks of a merged cell that belong to this frame. Returns one when they are the last.</summary>
        private int PaintTableSpanContent(PdfTableStyle style, TableSpanCellFlow span, double left, double width,
            double fullHeight, int completedRow, int? rowStructure) {
            var content = (OrderedSpanContent)span.Content!;
            NoteFlowFragment? fragment = FitTableSpanContent(style, span, span.Height, fullHeight, completedRow >= 0);
            bool starts = content.Cursor is { Unit: 0, Table: null };
            bool ends = AdvanceTableSpanContent(span, fragment);
            if (rowStructure == null && span.RowStructure != null) {
                int index = currentPage!.StructElements.IndexOf(span.RowStructure);
                if (index >= 0) rowStructure = index;
            }
            PaintOrderedCellFragment(style, span.Row, span.Cell, content.Flow, fragment, left, span.Top, width, span.Height,
                starts && ends && completedRow >= 0, !span.DestinationEmitted, rowStructure, header: span.Row < style.HeaderRowCount,
                span.LastFragmentRow - span.FirstFragmentRow + 1, cut: completedRow >= 0 && EndsInExactHeight(style, span));
            return ends ? 1 : 0;
        }
    }
}
