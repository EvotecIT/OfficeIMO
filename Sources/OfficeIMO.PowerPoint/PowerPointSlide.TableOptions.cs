namespace OfficeIMO.PowerPoint;

public partial class PowerPointSlide {
    private static void ApplyTableAlignments(PowerPointTable table, OfficeTableOptions? options) {
        if (options == null) return;
        for (int column = 0; column < table.ColumnCount && column < options.Alignments.Count; column++) {
            if (options.Alignments[column] is not { } alignment) continue;
            for (int row = 0; row < table.RowCount; row++) table.GetCell(row, column).HorizontalAlignment = alignment;
        }
    }
}
