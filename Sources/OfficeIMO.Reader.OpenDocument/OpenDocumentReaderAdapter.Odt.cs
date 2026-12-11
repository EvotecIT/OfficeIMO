using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    private static IEnumerable<ReaderChunk> ReadTextDocument(OdtDocument document, string sourceName, ReaderOptions options, ProjectionBudget budget,
        CancellationToken cancellationToken) {
        var headings = new string?[10];
        int blockIndex = 0;
        foreach (OdtContentBlock block in document.ContentBlocks) {
            cancellationToken.ThrowIfCancellationRequested();
            if (block.Table != null) {
                yield return BuildTableChunk(block.Table, sourceName, blockIndex, options, budget, cancellationToken);
                blockIndex++;
                continue;
            }

            OdtParagraph paragraph = block.Paragraph!;
            string text = budget.Read(paragraph.Text).Trim();
            int headingLevel = Math.Max(1, Math.Min(10, paragraph.HeadingLevel ?? 1));
            if (paragraph.IsHeading) {
                headings[headingLevel - 1] = text;
                for (int index = headingLevel; index < headings.Length; index++) headings[index] = null;
            }
            string? headingPath = string.Join(" > ", headings.Where(value => !string.IsNullOrWhiteSpace(value))!);
            if (text.Length > 0) yield return new ReaderChunk {
                Id = BuildId(sourceName, paragraph.IsHeading ? "heading" : "paragraph", blockIndex),
                Kind = ReaderInputKind.OpenDocument,
                Location = new ReaderLocation {
                    Path = sourceName,
                    BlockIndex = blockIndex,
                    SourceBlockIndex = blockIndex,
                    SourceBlockKind = paragraph.IsHeading ? "heading" : "paragraph",
                    HeadingPath = headingPath
                },
                Text = text,
                Markdown = options.Projection == ReaderProjection.TextAndMetadata ? null
                    : paragraph.IsHeading ? new string('#', Math.Min(6, headingLevel)) + " " + text : text
            };
            blockIndex++;
        }
    }

    private static ReaderChunk BuildTableChunk(OdtTable table, string sourceName, int blockIndex, ReaderOptions options, ProjectionBudget budget,
        CancellationToken cancellationToken) {
        IReadOnlyList<OdtTableRow> rows = table.Rows;
        int maximumRows = options.MaxTableRows > 0 ? options.MaxTableRows : 200;
        int count = Math.Min(maximumRows, rows.Count);
        budget.CheckTableCells(count);
        var selectedRows = new List<IReadOnlyList<OdtTableCell>>(count);
        int width = 1;
        foreach (var row in rows.Take(count)) {
            cancellationToken.ThrowIfCancellationRequested();
            var cells = row.Cells;
            width = Math.Max(width, Math.Min(cells.Count, MaximumTableColumns));
            budget.CheckTableCells(count * width);
            selectedRows.Add(cells);
        }
        int columnCount = Math.Min(MaximumTableColumns, selectedRows.Select(cells => cells.Count).DefaultIfEmpty().Max());
        budget.ReserveTableCells(checked(count * Math.Max(1, columnCount)));
        var projection = new OdtCellProjection(budget, maximumRows, cancellationToken);
        string[] columns = Enumerable.Range(1, columnCount).Select(index => "Column " + index.ToString(CultureInfo.InvariantCulture)).ToArray();
        var values = new List<IReadOnlyList<string>>(count);
        foreach (var cells in selectedRows) {
            cancellationToken.ThrowIfCancellationRequested();
            var row = new string[columnCount];
            int column = 0;
            foreach (var cell in cells.Take(columnCount)) row[column++] = projection.Read(cell);
            while (column < columnCount) row[column++] = string.Empty;
            values.Add(row);
        }
        bool rowsTruncated = rows.Count > maximumRows || projection.RowsTruncated;
        bool columnsTruncated = selectedRows.Any(cells => cells.Count > MaximumTableColumns) || projection.ColumnsTruncated;
        var readerTable = new ReaderTable {
            Title = table.Name,
            Kind = "odt-table",
            Columns = columns,
            Rows = values,
            TotalRowCount = rows.Count,
            Truncated = rowsTruncated || columnsTruncated,
            Location = new ReaderLocation { Path = sourceName, BlockIndex = blockIndex, SourceBlockIndex = blockIndex, SourceBlockKind = "table" }
        };
        string text = string.Join(Environment.NewLine, values.Select(row => string.Join("\t", row)));
        string? markdown = options.Projection == ReaderProjection.TextAndMetadata ? null : BuildTableMarkdown(columns, values);
        return new ReaderChunk {
            Id = BuildId(sourceName, "table", blockIndex),
            Kind = ReaderInputKind.OpenDocument,
            Location = readerTable.Location!,
            Text = text,
            Markdown = markdown,
            Tables = new[] { readerTable },
            Warnings = BuildTableWarnings(rowsTruncated, columnsTruncated)
        };
    }

    private static IReadOnlyList<string>? BuildTableWarnings(bool rowsTruncated, bool columnsTruncated) {
        if (!rowsTruncated && !columnsTruncated) return null;
        var warnings = new List<string>(2);
        if (rowsTruncated) warnings.Add("Table rows were truncated due to MaxTableRows.");
        if (columnsTruncated) warnings.Add("Table columns were truncated to 256 columns for bounded extraction.");
        return warnings;
    }

    private static string BuildTableMarkdown(IReadOnlyList<string> columns, IReadOnlyList<IReadOnlyList<string>> rows) {
        if (columns.Count == 0) return string.Empty;
        string Header(IEnumerable<string> cells) => "| " + string.Join(" | ", cells.Select(value => value.Replace("|", "\\|").Replace("\r\n", "\n").Replace("\n", "<br>"))) + " |";
        var lines = new List<string> { Header(columns), Header(columns.Select(_ => "---")) };
        lines.AddRange(rows.Select(Header));
        return string.Join(Environment.NewLine, lines);
    }
}
