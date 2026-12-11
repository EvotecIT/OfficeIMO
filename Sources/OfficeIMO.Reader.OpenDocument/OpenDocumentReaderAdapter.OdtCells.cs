using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    // All nested rows stream into the owning cell. Never construct a second ReaderTable
    // or expand a Cartesian product of repeated cells before charging the shared limits.
    private sealed class OdtCellProjection {
        private const int MaximumDepth = 32;
        private readonly ProjectionBudget _budget;
        private readonly int _maximumRows;
        private readonly CancellationToken _token;
        internal bool RowsTruncated { get; private set; }
        internal bool ColumnsTruncated { get; private set; }

        internal OdtCellProjection(ProjectionBudget budget, int maximumRows, CancellationToken token) {
            _budget = budget;
            _maximumRows = maximumRows;
            _token = token;
        }

        private int _remainingInCell;

        internal string Read(OdtTableCell cell) {
            _remainingInCell = OdfTextCodec.MaximumDecodedCharacters;
            var output = new StringBuilder();
            Visit(cell, 1, output, null);
            return output.ToString();
        }

        internal void VisitParagraphs(OdtTableCell cell, Action<OdtParagraph> visitor) =>
            Visit(cell, 1, null, visitor);

        private void Visit(OdtTableCell cell, int depth, StringBuilder? output, Action<OdtParagraph>? visitor) {
            _token.ThrowIfCancellationRequested();
            bool first = true;
            foreach (var block in cell.EnumerateContentBlocks()) {
                _token.ThrowIfCancellationRequested();
                if (!first) Append("\n");
                first = false;
                if (block.Paragraph is OdtParagraph paragraph) {
                    if (visitor != null) visitor(paragraph);
                    else output!.Append(_budget.ReadParagraph(paragraph, ref _remainingInCell));
                } else if (block.Table is OdtTable table) {
                    if (depth >= MaximumDepth) throw new ReaderResourceLimitException("OpenDocument.MaxTableDepth", MaximumDepth);
                    var rows = table.Rows;
                    RowsTruncated |= rows.Count > _maximumRows;
                    int count = Math.Min(rows.Count, _maximumRows);
                    if (count == 0) _budget.ReserveTableCells(1);
                    else _budget.CheckTableCells(count);
                    int rowIndex = 0;
                    foreach (var row in rows.Take(count)) {
                        _token.ThrowIfCancellationRequested();
                        if (rowIndex++ != 0) Append("\n");
                        var cells = row.Cells;
                        ColumnsTruncated |= cells.Count > MaximumTableColumns;
                        _budget.ReserveTableCells(Math.Max(1, Math.Min(cells.Count, MaximumTableColumns)));
                        int column = 0;
                        foreach (var nested in cells.Take(MaximumTableColumns)) {
                            if (column++ != 0) Append("\t");
                            Visit(nested, depth + 1, output, visitor);
                        }
                    }
                }
            }

            void Append(string text) {
                if (output == null) return;
                if (text.Length > _remainingInCell)
                    throw OdfTextCodec.Limit(nameof(OdfTextCodec.MaximumDecodedCharacters), OdfTextCodec.MaximumDecodedCharacters);
                _remainingInCell -= text.Length;
                output.Append(_budget.Read(text));
            }
        }
    }
}
