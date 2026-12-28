using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;
using static OfficeIMO.OpenXml.Internal.OfficeMathText;

namespace OfficeIMO.Word {
    internal static partial class WordMath {

        /// <summary>The columns a full grid of these rows has, or 1 when padding the short rows would take an unreasonable number of cells.</summary>
        internal static int CountArrayColumns<T>(IReadOnlyList<List<T>> rows) {
            int columns = rows.Count == 0 ? 1 : Math.Max(1, rows.Max(row => row.Count));
            long padding = rows.Sum(row => (long)columns - row.Count);
            return padding > MaximumLayoutGridCells ? 1 : columns;
        }

        private static void AppendEquationArrayField(StringBuilder builder, OfficeXmlNode element) =>
            AppendEquationArrayField(builder, element, node => AppendEquationField(builder, node));

        /// <summary>Writes an equation array as an EQ array switch, which fills its columns row by row and so needs every cell.</summary>
        internal static void AppendEquationArrayField(StringBuilder builder, OfficeXmlNode element, Action<OfficeXmlNode> appendNode) {
            List<List<List<ArrayRowPart>>> rows = SplitArrayRows(element);
            int columns = CountArrayColumns(rows);
            builder.Append("\\a\\co").Append(columns).Append('(');
            for (int row = 0; row < rows.Count; row++) {
                if (row > 0) builder.Append(',');
                for (int column = 0; column < Math.Max(columns, rows[row].Count); column++) {
                    if (column > 0 && columns > 1) builder.Append(',');
                    if (column >= rows[row].Count) continue;
                    foreach (ArrayRowPart part in rows[row][column]) {
                        if (part.Text != null) builder.Append(EscapeEquationFieldLiteral(part.Text));
                        else appendNode(part.Node);
                    }
                }
            }
            builder.Append(')');
        }
    }
}
