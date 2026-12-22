using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text;

namespace OfficeIMO.Word {
    internal static partial class WordMath {
        private const char ArrayMarker = '&';

        /// <summary>A piece of an equation array's row: a math node, or the text between two markers when <see cref="Text"/> is set.</summary>
        internal readonly struct ArrayRowPart {
            internal ArrayRowPart(OfficeXmlNode node, string? text = null) {
                Node = node;
                Text = text;
            }

            /// <summary>The math node, or the <c>m:t</c> the text comes from.</summary>
            internal OfficeXmlNode Node { get; }
            internal string? Text { get; }
        }

        /// <summary>
        /// Splits each row of an equation array where Word does: at an ampersand in the row's own runs. The markers alternate,
        /// so the first aligns the columns on both sides of it and the second starts the next pair of columns. An ampersand in
        /// normal text (<c>m:nor</c>) or inside a nested object is a character.
        /// </summary>
        internal static List<List<List<ArrayRowPart>>> SplitArrayRows(OfficeXmlNode array) => FindChildren(array, "e").Select(SplitArrayRow).ToList();

        private static List<List<ArrayRowPart>> SplitArrayRow(OfficeXmlNode row) {
            var cells = new List<List<ArrayRowPart>> { new List<ArrayRowPart>() };
            AppendArrayRowParts(cells, row);
            return cells;
        }

        private static void AppendArrayRowParts(List<List<ArrayRowPart>> cells, OfficeXmlNode container) {
            foreach (OfficeXmlNode child in MathChildren(container)) {
                if (IsMathProperties(child)) continue;
                // Word ignores m:aln in an array, but earlier versions of OfficeIMO separated columns with empty marked runs.
                if (IsAlignmentRun(child)) cells.Add(new List<ArrayRowPart>());
                else if (child.Is(MathNamespaceId, "r") && !IsNormalTextRun(child)) AppendArrayRunParts(cells, child);
                else if (child.NamespaceId != MathNamespaceId || child.LocalName is "oMath" or "oMathPara") AppendArrayRowParts(cells, child);
                else cells[cells.Count - 1].Add(new ArrayRowPart(child));
            }
        }

        private static void AppendArrayRunParts(List<List<ArrayRowPart>> cells, OfficeXmlNode run) {
            foreach (OfficeXmlNode child in MathChildren(run)) {
                if (IsMathProperties(child) || child.IsW("rPr")) continue;
                string text = child.Is(MathNamespaceId, "t") ? MathTokenText(child) : string.Empty;
                if (text.IndexOf(ArrayMarker) < 0) {
                    cells[cells.Count - 1].Add(new ArrayRowPart(child));
                    continue;
                }
                string[] fragments = text.Split(ArrayMarker);
                for (int index = 0; index < fragments.Length; index++) {
                    if (index > 0) cells.Add(new List<ArrayRowPart>());
                    if (fragments[index].Length > 0) cells[cells.Count - 1].Add(new ArrayRowPart(child, fragments[index]));
                }
            }
        }

        private static bool IsNormalTextRun(OfficeXmlNode run) =>
            FindFirstChild(FindFirstChild(run, "rPr"), "nor") is { Exists: true } normal && IsOn(normal);

        /// <summary>The columns a full grid of these rows has, or 1 when padding the short rows would take an unreasonable number of cells.</summary>
        internal static int CountArrayColumns(List<List<List<ArrayRowPart>>> rows) {
            int columns = rows.Count == 0 ? 1 : rows.Max(row => row.Count);
            long padding = rows.Sum(row => (long)columns - row.Count);
            return padding > MaximumLayoutGridCells ? 1 : columns;
        }

        private static void AppendEquationArrayText(BoundedStringBuilder builder, OfficeXmlNode element) {
            builder.Append("eqarray(");
            bool firstRow = true;
            foreach (List<List<ArrayRowPart>> row in SplitArrayRows(element)) {
                if (!firstRow) builder.Append(';');
                firstRow = false;
                for (int column = 0; column < row.Count; column++) {
                    // An alignment point shows nothing; only the start of another pair of columns leaves space.
                    if (column > 0 && column % 2 == 0) builder.Append(' ');
                    foreach (ArrayRowPart part in row[column]) {
                        if (part.Text != null) builder.Append(part.Text);
                        else AppendText(builder, part.Node);
                    }
                }
            }
            builder.Append(')');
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
