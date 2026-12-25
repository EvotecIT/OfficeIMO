using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static void ConvertTable(WordTableInfo source, OdtDocument targetDocument,
        WordOdtExportOptions options, OdfImageValidationBudget imageValidationBudget,
        ref int hyperlinks, ref int images, ref int unsupportedImages,
        ref int bookmarks, NoteMappingStats notes, XElement? container = null) {
        int rows = Math.Max(1, source.RowCount);
        int columns = source.GridColumnCount;
        OdtTable target = container == null
            ? targetDocument.AddTable(rows, columns, source.Title)
            : targetDocument.AddTable(container, rows, columns, source.Title);
        var covered = new bool[rows, columns];
        foreach (WordTableRowInfo row in source.Rows) {
            foreach (WordTableCellInfo cell in row.Cells) {
                int column = (int)cell.LogicalColumnIndex;
                if (row.RowIndex < 0 || row.RowIndex >= rows || covered[row.RowIndex, column]) continue;
                OdtTableCell targetCell = target.Cell(row.RowIndex, column);
                // A new cell holds an empty paragraph, which the first paragraph of the source fills.
                bool first = true;
                foreach (WordBlockInfo block in cell.Content) {
                    if (block is WordTableInfo nested) {
                        if (first) targetCell.Element.RemoveNodes();
                        ConvertTable(nested, targetDocument, options, imageValidationBudget, ref hyperlinks, ref images,
                            ref unsupportedImages, ref bookmarks, notes, targetCell.Element);
                    } else {
                        CopyParagraph((WordParagraphInfo)block, first ? targetCell.Paragraphs[0] : targetCell.AddParagraph(), options,
                            imageValidationBudget, ref hyperlinks, ref images, ref unsupportedImages, ref bookmarks, notes);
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
    }

    private static void ConvertTable(OdtTable source, WordDocument targetDocument,
        OdtWordExportOptions options, CultureInfo textCaseCulture,
        ref int hyperlinks, ref int externalHyperlinks, ref int images,
        ref int bookmarks, ref int approximatedRuns, ref int approximatedBookmarkRanges, ref int unsupportedMeasurements,
        ref int approximatedFontFamilyLists, ref int unsupportedFontFamilies,
        ref int mappedFields, ref int unsupportedFields,
        HashSet<System.Xml.Linq.XElement> handledFieldElements, NoteMappingStats notes,
        OdfConversionReport report, WordTableCell? parentCell = null) {
        int rows = Math.Max(1, source.Rows.Count);
        int columns = Math.Max(1, source.Rows.Select(row => row.Cells.Count).DefaultIfEmpty(1).Max());
        WordTable target = parentCell == null ? targetDocument.AddTable(rows, columns) : parentCell.AddTable(rows, columns);
        var merges = new List<(int Row, int Column, int RowSpan, int ColumnSpan)>();
        for (int row = 0; row < source.Rows.Count; row++) {
            IReadOnlyList<OdtTableCell> cells = source.Rows[row].Cells;
            for (int column = 0; column < cells.Count && column < columns; column++) {
                OdtTableCell cell = cells[column];
                if (cell.IsCovered) continue;
                WordTableCell targetCell = target.Rows[row].Cells[column];
                bool firstBlock = true;
                var listState = new OdtListConversionState();
                foreach (OdtContentBlock block in cell.ReadContentBlocks()) {
                    if (block.Table != null) {
                        ConvertTable(block.Table, targetDocument, options, textCaseCulture, ref hyperlinks, ref externalHyperlinks,
                            ref images, ref bookmarks, ref approximatedRuns, ref approximatedBookmarkRanges,
                            ref unsupportedMeasurements, ref approximatedFontFamilyLists, ref unsupportedFontFamilies,
                            ref mappedFields, ref unsupportedFields, handledFieldElements, notes, report, targetCell);
                        report.Add("nested-tables", OdfConversionMappingStatus.Converted, 1);
                    } else {
                        WordParagraph targetParagraph;
                        if (block.IsListItem) {
                            targetParagraph = listState.AddParagraph(block,
                                ordered => targetCell.AddList(ordered ? WordListStyle.Numbered : WordListStyle.Bulleted),
                                () => targetCell.AddParagraph(removeExistingParagraphs: firstBlock), paragraph => {
                                    paragraph.Detach();
                                    targetCell.AddParagraph(paragraph);
                                }, report, out bool createdList);
                            if (createdList) {
                                report.Add("table-cell-lists", OdfConversionMappingStatus.Converted, 1);
                            }
                        } else {
                            targetParagraph = targetCell.AddParagraph(removeExistingParagraphs: firstBlock);
                        }
                        if (block.Paragraph!.IsHeading) {
                            if (block.Paragraph.HeadingLevel > 9) report.Add("heading-levels", OdfConversionMappingStatus.Approximated, 1);
                            targetParagraph.Style = HeadingStyle(block.Paragraph.HeadingLevel ?? 1);
                        }
                        CopyParagraph(block.Paragraph!, targetParagraph, options, textCaseCulture, ref hyperlinks,
                            ref externalHyperlinks, ref images, ref bookmarks, ref approximatedRuns,
                            ref approximatedBookmarkRanges, ref unsupportedMeasurements,
                            ref approximatedFontFamilyLists, ref unsupportedFontFamilies,
                            ref mappedFields, ref unsupportedFields, handledFieldElements, notes);
                    }
                    firstBlock = false;
                }
                if (cell.RowSpan > 1 || cell.ColumnSpan > 1) merges.Add((row, column, cell.RowSpan, cell.ColumnSpan));
            }
        }
        foreach (var merge in merges) {
            int rowSpan = Math.Min(merge.RowSpan, rows - merge.Row);
            int columnSpan = Math.Min(merge.ColumnSpan, columns - merge.Column);
            target.MergeCells(merge.Row, merge.Column, rowSpan, columnSpan);
        }
    }

    private static IEnumerable<WordParagraphInfo> EnumerateTableParagraphs(WordTableInfo table) =>
        EnumerateNestedTables(table).Prepend(table).SelectMany(item => item.Rows).SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs);

    private static IEnumerable<WordTableInfo> EnumerateNestedTables(WordTableInfo table) =>
        table.Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Content).OfType<WordTableInfo>()
            .SelectMany(nested => EnumerateNestedTables(nested).Prepend(nested));

    private static IEnumerable<OdtParagraph> EnumerateTableParagraphs(OdtTable table) {
        foreach (OdtTableRow row in table.Rows) foreach (OdtTableCell cell in row.Cells) {
            foreach (OdtContentBlock block in cell.ReadContentBlocks()) {
                if (block.Paragraph != null) yield return block.Paragraph;
                else foreach (OdtParagraph paragraph in EnumerateTableParagraphs(block.Table!)) yield return paragraph;
            }
        }
    }

    // Work from physical XML runs, before any logical-row enumeration, image
    // inspection or target allocation. Nested tables multiply with their parent cells.
    private static void ValidateOdtTableExpansion(OdtDocument source, OdtWordExportOptions options) {
        long remaining = options.MaxTableCells;
        long remainingCharacters = options.MaxTableTextCharacters;
        foreach (OdtContentBlock block in source.ContentBlocks) {
            if (block.Table != null) Inspect(block.Table.Element, 1, 1);
        }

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
