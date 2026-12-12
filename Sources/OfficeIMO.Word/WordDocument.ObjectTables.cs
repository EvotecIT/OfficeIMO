using System.Diagnostics.CodeAnalysis;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Adds a table from runtime objects by projecting their public properties or dictionary keys into columns.
        /// </summary>
        /// <param name="items">Objects to insert into the table. Column names come from the first item.</param>
        /// <param name="options">Common column selection, ordering, header, formatting, alignment, name and caption options. Pass <see cref="WordTableOptions"/> to choose the table style and layout mode.</param>
        /// <returns>The created <see cref="WordTable"/>.</returns>
        [RequiresUnreferencedCode("Uses reflection over arbitrary object graphs. For AOT-safe usage, use AddTable<T> with declared rows or pre-flatten items.")]
#pragma warning disable RS0026 // Same shape as MarkdownDocument.AddTable(object?, OfficeTableOptions?); a required options parameter would instead break RS0027 for the shipped typed overloads.
        [PowerForge.Fluent.FluentScope]
        public WordTable AddTable(IEnumerable<object?> items, OfficeTableOptions? options = null) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(items);

            ObjectDataHelpers.ValidateTableAlignments(options);
            var list = items.ToList();
            if (list.Count == 0) {
                throw new ArgumentException("Provide at least one data row.", nameof(items));
            }
            if (list.Any(item => item == null)) {
                throw new ArgumentException("Data rows cannot contain null entries.", nameof(items));
            }

            var columns = ObjectDataHelpers.SelectTableColumns(ObjectDataHelpers.GetColumnNames(list[0]!), options);
            if (columns.Length == 0) {
                throw new InvalidOperationException("Unable to infer column names. Use objects with properties or dictionaries, and check the Include and Exclude options.");
            }

            bool includeHeader = options?.IncludeHeaders ?? true;
            var table = CreateOptionsTable(list.Count + (includeHeader ? 1 : 0), columns.Length, options);

            int offset = includeHeader ? 1 : 0;
            if (includeHeader) {
                SetCellTexts(table, 0, 1, columns.Length, (_, c) => ObjectDataHelpers.GetTableHeader(columns[c], options));
            }
            SetCellTexts(table, offset, list.Count, columns.Length,
                (row, c) => ObjectDataHelpers.FormatTableValue(columns[c], ObjectDataHelpers.GetValue(list[row]!, columns[c]), options)?.ToString() ?? string.Empty);

            ApplyTableAlignments(table, options);
            return table;
        }

        /// <summary>
        /// Writes the text of <paramref name="rowCount"/> rows starting at <paramref name="firstRow"/>. The row list and
        /// each row's cells are read once: every text write changes the table's tree, which would otherwise rebuild the
        /// row list for each cell.
        /// </summary>
        private static void SetCellTexts(WordTable table, int firstRow, int rowCount, int columnCount, Func<int, int, string> text) {
            IReadOnlyList<WordTableRow> rows = table.Rows ?? throw new InvalidOperationException("Table rows collection is missing.");
            for (int row = 0; row < rowCount; row++) {
                IReadOnlyList<WordTableCell> cells = rows[firstRow + row].Cells ?? throw new InvalidOperationException("Table cells collection is missing.");
                for (int column = 0; column < columnCount; column++) {
                    WordTableCell cell = cells[column];
                    IReadOnlyList<WordParagraph> paragraphs = cell.Paragraphs;
                    (paragraphs.Count > 0 ? paragraphs[0] : cell.AddParagraph()).Text = text(row, column);
                }
            }
        }
    }
}
