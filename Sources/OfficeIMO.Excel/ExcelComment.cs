namespace OfficeIMO.Excel {
    /// <summary>
    /// A comment (note) attached to a worksheet cell. Reads and edits go to the workbook, so the
    /// values always reflect the comment as it is now.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelComment {
        internal ExcelComment(ExcelSheet sheet, int row, int column) {
            Sheet = sheet;
            Row = row;
            Column = column;
        }

        /// <summary>The worksheet that holds the comment.</summary>
        public ExcelSheet Sheet { get; }

        /// <summary>1-based row index of the cell the comment is attached to.</summary>
        public int Row { get; }

        /// <summary>1-based column index of the cell the comment is attached to.</summary>
        public int Column { get; }

        /// <summary>A1 reference of the cell the comment is attached to.</summary>
        public string CellReference => ExcelA1.CellReference(Row, Column);

        /// <summary>The comment text. Setting it replaces the text and any rich formatting.</summary>
        /// <exception cref="InvalidOperationException">The comment was removed.</exception>
        public string Text {
            get => Sheet.ReadComment(Row, Column).Text;
            set {
                ArgumentException.ThrowIfNullOrEmpty(value);
                Sheet.UpdateComment(Row, Column, new[] { new ExcelRichTextRun(value) }, author: null);
            }
        }

        /// <summary>The comment text as rich text runs. Setting it replaces the text.</summary>
        /// <exception cref="InvalidOperationException">The comment was removed.</exception>
        public IReadOnlyList<ExcelRichTextRun> RichTextRuns {
            get => Sheet.ReadComment(Row, Column).RichTextRuns;
            set {
                ArgumentNullException.ThrowIfNull(value);
                Sheet.UpdateComment(Row, Column, value, author: null);
            }
        }

        /// <summary>The comment author's display name. Setting null or blank writes "OfficeIMO".</summary>
        /// <exception cref="InvalidOperationException">The comment was removed.</exception>
        public string? Author {
            get => Sheet.ReadComment(Row, Column).Author;
            set => Sheet.UpdateComment(Row, Column, runs: null, author: value ?? string.Empty);
        }

        /// <summary>Removes the comment from its cell.</summary>
        public void Remove() => Sheet.ClearComment(Row, Column);
    }
}
