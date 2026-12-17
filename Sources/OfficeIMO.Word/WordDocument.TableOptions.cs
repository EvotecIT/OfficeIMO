namespace OfficeIMO.Word;

public partial class WordDocument {
    private static void ApplyTableAlignments(WordTable table, OfficeTableOptions? options) {
        OfficeIMO.Core.Internal.ObjectDataHelpers.ValidateTableAlignments(options);
        if (options == null) return;
        foreach (var row in table.Rows) {
            for (int column = 0; column < row.Cells.Count && column < options.Alignments.Count; column++) {
                if (options.Alignments[column] is not { } alignment) continue;
                var native = WordTextFormattingMaps.ToWord(alignment, null);
                foreach (var paragraph in row.Cells[column].Paragraphs) paragraph.Justification = native;
            }
        }
    }
}
