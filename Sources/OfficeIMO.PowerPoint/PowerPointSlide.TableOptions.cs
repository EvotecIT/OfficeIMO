namespace OfficeIMO.PowerPoint;

public partial class PowerPointSlide {
    private static void ValidateTableOptions(OfficeTableOptions? options) {
        if (options == null) return;
        if (options.GetType() != typeof(OfficeTableOptions) && options is not PowerPointTableOptions)
            throw new ArgumentException("Pass OfficeTableOptions or PowerPointTableOptions; " + options.GetType().Name + " belongs to another format.", nameof(options));
        if (options.Caption != null)
            throw new NotSupportedException("PowerPoint tables have no visible caption. Add a text box next to the table, or use OfficeTableOptions.Name for the graphic-frame name.");
    }

    private static void ApplyTableOptions(PowerPointTable table, OfficeTableOptions? options) {
        if (options == null) return;
        if (options.Name != null) table.Name = options.Name;
        if (options is not PowerPointTableOptions style) return;
        if (style.Style != null) {
            table.ApplyStyle(style.Style, style.FirstRow, style.LastRow, style.FirstColumn, style.LastColumn,
                style.BandedRows, style.BandedColumns);
            return;
        }
        if (style.FirstRow.HasValue) table.FirstRow = style.FirstRow.Value;
        if (style.LastRow.HasValue) table.LastRow = style.LastRow.Value;
        if (style.FirstColumn.HasValue) table.FirstColumn = style.FirstColumn.Value;
        if (style.LastColumn.HasValue) table.LastColumn = style.LastColumn.Value;
        if (style.BandedRows.HasValue) table.BandedRows = style.BandedRows.Value;
        if (style.BandedColumns.HasValue) table.BandedColumns = style.BandedColumns.Value;
    }

    private static void ApplyTableAlignments(PowerPointTable table, OfficeTableOptions? options) {
        if (options == null) return;
        for (int column = 0; column < table.ColumnCount && column < options.Alignments.Count; column++) {
            if (options.Alignments[column] is not { } alignment) continue;
            for (int row = 0; row < table.RowCount; row++) table.GetCell(row, column).HorizontalAlignment = alignment;
        }
    }
}
