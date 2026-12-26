using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;
using static OfficeIMO.OpenXml.Internal.OfficeMathText;

namespace OfficeIMO.Word {
    internal static partial class WordMath {

        /// <summary>The columns a full grid of these rows has, or 1 when padding the short rows would take an unreasonable number of cells.</summary>
        internal static int CountArrayColumns(List<List<List<ArrayRowPart>>> rows) {
            int columns = rows.Count == 0 ? 1 : rows.Max(row => row.Count);
            long padding = rows.Sum(row => (long)columns - row.Count);
            return padding > MaximumLayoutGridCells ? 1 : columns;
        }

        private static void AppendEquationArrayLatex(StringBuilder builder, OfficeXmlNode element) {
            // The markers of "aligned" alternate as Word's do.
            builder.Append("\\begin{aligned}");
            bool firstRow = true;
            foreach (List<List<ArrayRowPart>> row in SplitArrayRows(element)) {
                if (!firstRow) builder.Append(" \\\\ ");
                firstRow = false;
                for (int column = 0; column < row.Count; column++) {
                    if (column > 0) builder.Append(" & ");
                    foreach (ArrayRowPart part in row[column]) {
                        if (part.Text != null) builder.Append(EscapeLatex(part.Text));
                        else AppendLatex(builder, part.Node);
                    }
                }
            }
            builder.Append("\\end{aligned}");
        }

        private static void AppendEquationArrayMathMl(BoundedStringBuilder builder, OfficeXmlNode element) {
            List<List<List<ArrayRowPart>>> rows = SplitArrayRows(element);
            int columns = rows.Count == 0 ? 1 : rows.Max(row => row.Count);
            builder.Append("<mtable");
            if (columns > 1) {
                builder.Append(" columnalign=\"right");
                for (int column = 1; column < columns; column++) builder.Append(column % 2 == 1 ? " left" : " right");
                builder.Append("\" columnspacing=\"0em");
                for (int gap = 1; gap < columns - 1; gap++) builder.Append(gap % 2 == 1 ? " 1em" : " 0em");
                builder.Append('"');
            }
            builder.Append('>');
            foreach (List<List<ArrayRowPart>> row in rows) {
                builder.Append("<mtr>");
                foreach (List<ArrayRowPart> cell in row) {
                    builder.Append("<mtd>");
                    foreach (ArrayRowPart part in cell) {
                        if (part.Text != null) {
                            builder.Append("<mtext>");
                            AppendEscapedXml(builder, part.Text);
                            builder.Append("</mtext>");
                        } else {
                            AppendMathMl(builder, part.Node);
                        }
                    }
                    builder.Append("</mtd>");
                }
                builder.Append("</mtr>");
            }
            builder.Append("</mtable>");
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
