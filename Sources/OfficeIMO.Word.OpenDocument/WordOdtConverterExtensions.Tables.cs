using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static void ConvertTable(WordTableInfo source, OdtExportContext context,
        ref int hyperlinks, ref int images, ref int unsupportedImages,
        ref int bookmarks, NoteMappingStats notes, XElement? container = null, double? available = null) {
        int rows = Math.Max(1, source.RowCount);
        int columns = source.GridColumnCount;
        OdtTable target = container == null
            ? context.Target.AddTable(rows, columns, source.Title)
            : context.Target.AddTable(container, rows, columns, source.Title);
        double[] widths = WriteTableLayout(source, target, columns, available ?? context.TextWidth.ToPoints(), context);
        var covered = new bool[rows, columns];
        IReadOnlyList<OdtTableRow> targetRows = target.Rows;
        foreach (WordTableRowInfo row in source.Rows) {
            if (row.RowIndex < 0 || row.RowIndex >= rows) continue;
            IReadOnlyList<OdtTableCell> targetCells = targetRows[row.RowIndex].Cells;
            foreach (WordTableCellInfo cell in row.Cells) {
                int column = (int)cell.LogicalColumnIndex;
                if (covered[row.RowIndex, column]) continue;
                OdtTableCell targetCell = targetCells[column];
                WriteCell(source, cell, targetCell, context);
                // A new cell holds an empty paragraph, which the first paragraph of the source fills.
                bool first = true;
                foreach (WordBlockInfo block in cell.Content) {
                    if (block is WordTableInfo nested) {
                        if (first) targetCell.Element.RemoveNodes();
                        ConvertTable(nested, context, ref hyperlinks, ref images,
                            ref unsupportedImages, ref bookmarks, notes, targetCell.Element,
                            Math.Max(36D, widths.Skip(column).Take(cell.ColumnSpan).Sum() - Padding(cell, "left") - Padding(cell, "right")));
                    } else {
                        CopyParagraph((WordParagraphInfo)block, first ? targetCell.Paragraphs[0] : targetCell.AddParagraph(), context, ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
                    }
                    first = false;
                }
                int rowSpan = Math.Min(cell.RowSpan, rows - row.RowIndex);
                int columnSpan = Math.Min(cell.ColumnSpan, columns - column);
                if (rowSpan > 1 || columnSpan > 1) {
                    target.MergeCells(row.RowIndex, column, rowSpan, columnSpan);
                    for (int y = 0; y < rowSpan; y++) for (int x = 0; x < columnSpan; x++)
                            if (x != 0 || y != 0) covered[row.RowIndex + y, column + x] = true;
                }
            }
        }

        double Padding(WordTableCellInfo cell, string side) => cell.Source == null ? 5.4D
            : WordRunFormatting.ResolveTableCellMarginTwips(cell.Source, source.Source!, side) / 20D;
    }

    private static void ConvertTable(OdtTable source, OdtWordTarget container, OdtImportContext context, double available) {
        IReadOnlyList<OdtTableRow> sourceRows = source.Rows;
        int rows = Math.Max(1, sourceRows.Count);
        int columns = Math.Max(1, sourceRows.Select(row => row.Cells.Count).DefaultIfEmpty(1).Max());
        WordTable target = container.AddTable(rows, columns);
        double[]? widths = ApplyTableLayout(source, sourceRows, target, columns, available, context);
        var merges = new List<(int Row, int Column, int RowSpan, int ColumnSpan)>();
        for (int row = 0; row < sourceRows.Count; row++) {
            IReadOnlyList<OdtTableCell> cells = sourceRows[row].Cells;
            for (int column = 0; column < cells.Count && column < columns; column++) {
                OdtTableCell cell = cells[column];
                if (cell.IsCovered) continue;
                double inside = widths == null ? available * Math.Max(1, cell.ColumnSpan) / columns - 10.8D
                    : widths.Skip(column).Take(Math.Max(1, cell.ColumnSpan)).Sum() - Padding(cell, "left") - Padding(cell, "right");
                CopyBlocks(cell.Element, OdtWordTarget.For(target.Rows[row].Cells[column], container.AllowsNotes), context, Math.Max(36D, inside));
                if (cell.RowSpan > 1 || cell.ColumnSpan > 1) merges.Add((row, column, cell.RowSpan, cell.ColumnSpan));
            }
        }
        foreach (var merge in merges) {
            int rowSpan = Math.Min(merge.RowSpan, rows - merge.Row);
            int columnSpan = Math.Min(merge.ColumnSpan, columns - merge.Column);
            target.MergeCells(merge.Row, merge.Column, rowSpan, columnSpan);
        }
        // Word breaks the page before a table through the first paragraph in it.
        if (container.IsBody && context.Styles.Read(source.Element, OdfStyleFamily.Table, OdfNamespaces.Fo + "break-before") == "page" &&
            context.PageStyles.StartsAt(source.Element) == null && target.Rows[0].Cells[0].Paragraphs.FirstOrDefault() is { } opening) opening.PageBreakBefore = true;
        if (IsInHiddenSection(source.Element)) HideContent(target.Node());

        double Padding(OdtTableCell cell, string side) => Math.Max(0D, ReadPoints(context.Styles.Read(cell.Element, OdfStyleFamily.TableCell,
            OdfNamespaces.Fo + ("padding-" + side), OdfNamespaces.Fo + "padding")) ?? 0D);
    }

    private static IEnumerable<WordParagraphInfo> EnumerateTableParagraphs(WordTableInfo table) =>
        EnumerateNestedTables(table).Prepend(table).SelectMany(item => item.Rows).SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs);

    private static IEnumerable<WordTableInfo> EnumerateNestedTables(WordTableInfo table) =>
        table.Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Content).OfType<WordTableInfo>()
            .SelectMany(nested => EnumerateNestedTables(nested).Prepend(nested));

    /// <summary>All paragraphs of a story, including those in table cells.</summary>
    private static IEnumerable<OdtParagraph> EnumerateStoryParagraphs(OdtDocument document, XElement container) {
        foreach (OdtContentBlock block in document.EnumerateStoryBlocks(container)) {
            if (block.Paragraph != null) yield return block.Paragraph;
            else foreach (OdtTableRow row in block.Table!.Rows) foreach (OdtTableCell cell in row.Cells)
                foreach (OdtParagraph paragraph in EnumerateStoryParagraphs(document, cell.Element)) yield return paragraph;
        }
    }

    // Work from physical XML runs, before any logical-row enumeration, image
    // inspection or target allocation. Nested tables multiply with their parent cells.
    private static void ValidateOdtTableExpansion(OdtDocument source, OdtPageStyles pageStyles, OdtWordExportOptions options) {
        long remaining = options.MaxTableCells;
        var blockTables = new HashSet<XElement>();
        long remainingCharacters = options.MaxTableTextCharacters;
        // A header or footer that also fills a first-page or even-page slot is written once for each slot.
        List<XElement> stories = pageStyles.StoriesToWrite()
            .Where(part => options.IncludeHeadersAndFooters && part.IsDisplayed).Select(part => part.Element).Prepend(source.TextBody).ToList();
        foreach (XElement story in stories) foreach (OdtContentBlock block in source.EnumerateStoryBlocks(story)) {
            if (block.Table == null) continue;
            blockTables.Add(OdtDocument.SourceOf(block.Table.Element));
            Inspect(block.Table.Element, 1, 1);
        }
        // Text boxes inside paragraphs keep their tables too, unless the text of the box joins its line.
        foreach (XElement story in stories) foreach (XElement table in story.Descendants(OdfNamespaces.Table + "table"))
            if (!blockTables.Contains(table) && !table.Ancestors(OdfNamespaces.Table + "table").Any() && !table.Ancestors(OdfNamespaces.Text + "note-body").Any() &&
                !table.Ancestors(OdfNamespaces.Text + "tracked-changes").Any() && table.Ancestors(OdfNamespaces.Draw + "text-box").LastOrDefault()?.Parent is { } frame && CanKeepTextBox(frame)) Inspect(table, 1, 1);
        // Notes stand inside paragraphs. One in a table cell is inspected with that table.
        foreach (XElement table in source.TextBody.Descendants(OdfNamespaces.Text + "note-body").Descendants(OdfNamespaces.Table + "table")
            .Where(table => !table.Ancestors(OdfNamespaces.Table + "table").Any() && !table.Ancestors(OdfNamespaces.Text + "tracked-changes").Any()))
            Inspect(table, 1, 1);

        void Inspect(XElement table, long copies, int depth) {
            if (depth > options.MaxTableDepth) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableDepth", options.MaxTableDepth, message: "ODT table nesting exceeds MaxTableDepth.");
            long rows = 0, columns = 1;
            foreach (XElement row in OdfTableRowElements.Enumerate(table)) {
                long repeats = OdsRepeatModel.Read(row, OdfNamespaces.Table + "number-rows-repeated");
                if (repeats > options.MaxTableRows - rows) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableRows", options.MaxTableRows, message: "ODT table exceeds MaxTableRows.");
                rows += repeats;
                long width = 0;
                foreach (XElement cell in Cells(row)) {
                    long cellRepeats = OdsRepeatModel.Read(cell, OdfNamespaces.Table + "number-columns-repeated");
                    if (cellRepeats > options.MaxTableColumns - width) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableColumns", options.MaxTableColumns, message: "ODT table exceeds MaxTableColumns.");
                    width += cellRepeats;
                }
                columns = Math.Max(columns, width);
            }
            rows = Math.Max(1, rows);
            long perCopy = rows * columns;
            if (copies > remaining / perCopy) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableCells", null, message: "ODT tables exceed MaxTableCells.");
            remaining -= copies * perCopy;
            foreach (XElement row in OdfTableRowElements.Enumerate(table)) foreach (XElement cell in Cells(row)) {
                long rowRepeats = OdsRepeatModel.Read(row, OdfNamespaces.Table + "number-rows-repeated");
                long cellRepeats = OdsRepeatModel.Read(cell, OdfNamespaces.Table + "number-columns-repeated");
                long occurrences = copies * rowRepeats * cellRepeats;
                foreach (XElement paragraph in cell.Descendants().Where(element =>
                    (element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h") &&
                    element.Ancestors(OdfNamespaces.Table + "table").FirstOrDefault() == table)) {
                    int characters = new OdtParagraph(source, paragraph).Text.Length;
                    if (characters != 0 && occurrences > remainingCharacters / characters) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableTextCharacters", null, message: "ODT table text exceeds MaxTableTextCharacters.");
                    }
                    remainingCharacters -= occurrences * characters;
                }
                foreach (XElement nested in cell.Descendants(OdfNamespaces.Table + "table")
                    .Where(candidate => candidate.Ancestors(OdfNamespaces.Table + "table").FirstOrDefault() == table)) {
                    // A nested table allocates at least one cell per copy.
                    if (copies > remaining / rowRepeats / cellRepeats) throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableCells", null, message: "ODT tables exceed MaxTableCells.");
                    Inspect(nested, copies * rowRepeats * cellRepeats, depth + 1);
                }
            }
        }
        IEnumerable<XElement> Cells(XElement row) => row.Elements().Where(element =>
            element.Name == OdfNamespaces.Table + "table-cell" || element.Name == OdfNamespaces.Table + "covered-table-cell");
    }
}
