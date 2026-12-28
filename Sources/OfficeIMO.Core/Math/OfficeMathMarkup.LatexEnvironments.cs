using System.Text;

namespace OfficeIMO.Drawing;

public static partial class OfficeMathMarkup {
    private sealed partial class LatexParser {
        // The fences around the cell grid of each matrix environment.
        private static readonly Dictionary<string, (string Left, string Right)> MatrixFences = new Dictionary<string, (string Left, string Right)>(StringComparer.Ordinal) {
            ["matrix"] = (string.Empty, string.Empty), ["smallmatrix"] = (string.Empty, string.Empty), ["pmatrix"] = ("(", ")"), ["bmatrix"] = ("[", "]"),
            ["Bmatrix"] = ("{", "}"), ["vmatrix"] = ("|", "|"), ["Vmatrix"] = ("‖", "‖"),
            ["cases"] = ("{", string.Empty), ["dcases"] = ("{", string.Empty), ["rcases"] = (string.Empty, "}")
        };

        internal static string? FindMatrixEnvironment(string left, string right, string alignment) {
            foreach (KeyValuePair<string, (string Left, string Right)> environment in MatrixFences) {
                bool cases = environment.Key.EndsWith("cases", StringComparison.Ordinal);
                // The matrix in brackets is a node of its own.
                if (environment.Key != "bmatrix" && environment.Value == (left, right) && alignment.All(letter => letter == (cases ? 'l' : 'c'))) return environment.Key;
            }
            return null;
        }

        private OfficeMathExpression ParseEnvironment() {
            string environment = ReadGroupSource();
            string name = environment.EndsWith("*", StringComparison.Ordinal) ? environment.Substring(0, environment.Length - 1) : environment;
            bool array = name == "array", matrix = MatrixFences.TryGetValue(name, out (string Left, string Right) fences);
            bool aligned = name is "aligned" or "align" or "split" or "eqnarray" or "alignat" or "alignedat" or "flalign";
            bool stacked = name is "gathered" or "gather" or "multline";
            bool plain = name is "equation" or "displaymath" or "math";
            if (!array && !matrix && !aligned && !stacked && !plain) {
                throw Error("Unsupported mathematical environment '" + environment + "'.");
            }

            string? alignment = null;
            if (matrix && environment != name && ReadOptionSource() is { } star) alignment = star;
            else if ((array || name is "aligned" or "gathered") && ReadOptionSource() is { } vertical && vertical.Trim() is not ("t" or "b" or "c")) {
                throw Error("Unsupported vertical position '" + vertical + "'.");
            }
            if (array) alignment = ReadGroupSource();
            if (name is "alignat" or "alignedat") ReadGroupSource();
            alignment = alignment?.Replace(" ", string.Empty);
            if (alignment != null && (alignment.Length == 0 || alignment.Any(column => column is not ('l' or 'c' or 'r')))) {
                throw Error("Unsupported column layout '" + alignment + "'.");
            }

            int end = FindMatchingEnvironmentEnd(environment, out int next);
            if (end < 0) throw Error("The \\begin{" + environment + "} environment has no matching end.");
            string body = _text.Substring(_position, end - _position);
            _position = next;
            if (plain) return ParseNested(body);

            IReadOnlyList<IReadOnlyList<string>> sourceRows = SplitEnvironmentBody(body);
            int rows = sourceRows.Count, columns = sourceRows.Max(row => row.Count);
            if (stacked) return OfficeMath.Stack(sourceRows.Select(ParseRow).ToArray());
            if (array && columns > alignment!.Length) throw Error("A row has more cells than the array has columns.");
            var cells = new List<OfficeMathExpression>(_environmentBudget.ReserveCells(rows, columns));
            foreach (IReadOnlyList<string> row in sourceRows) {
                for (int column = 0; column < columns; column++) cells.Add(column < row.Count ? ParseCell(row[column]) : OfficeMath.Text(string.Empty));
            }
            if (aligned) return OfficeMath.EquationArray(rows, columns, cells.ToArray());
            if (name == "bmatrix" && alignment == null) return OfficeMath.Matrix(rows, columns, cells.ToArray());
            string letters = array ? alignment!.Substring(0, columns) : new string(alignment?[0] ?? (name.EndsWith("cases", StringComparison.Ordinal) ? 'l' : 'c'), columns);
            OfficeMathExpression grid = Grid(rows, columns, letters, cells);
            return fences.Left is null or "" && fences.Right is null or "" ? grid : OfficeMath.Delimited(grid, fences.Left!, fences.Right!);
        }

        private OfficeMathExpression ParseCell(string source) => string.IsNullOrWhiteSpace(source) ? OfficeMath.Text(string.Empty) : ParseNested(source);

        private OfficeMathExpression ParseRow(IReadOnlyList<string> cells) => CollapseRow(cells.Select(ParseCell));

        private OfficeMathExpression ParseSubstack() => OfficeMath.StretchStack(SplitEnvironmentBody(ReadGroupSource()).Select(ParseRow).ToArray());

        private int FindMatchingEnvironmentEnd(string environment, out int next) {
            var stack = new Stack<string>();
            stack.Push(environment);
            next = _position;
            for (int index = _position; index < _text.Length; index++) {
                if (_text[index] != '\\') continue;
                if (!TryReadEnvironmentCommand(_text, index, out bool begin, out string? name, out next)) {
                    index++;
                    continue;
                }
                if (begin) stack.Push(name!);
                else {
                    if (!string.Equals(stack.Peek(), name, StringComparison.Ordinal)) throw Error("Mismatched mathematical environment end.");
                    stack.Pop();
                    if (stack.Count == 0) return index;
                }
                index = next - 1;
            }
            return -1;
        }

        private static IReadOnlyList<IReadOnlyList<string>> SplitEnvironmentBody(string body) {
            var rows = new List<IReadOnlyList<string>>();
            var row = new List<string>();
            var cell = new StringBuilder();
            int braceDepth = 0;
            int environmentDepth = 0;
            for (int index = 0; index < body.Length; index++) {
                char value = body[index];
                if (value == '\\' && TryReadEnvironmentCommand(body, index, out bool begin, out _, out int next)) {
                    environmentDepth += begin ? 1 : -1;
                    cell.Append(body, index, next - index);
                    index = next - 1;
                    continue;
                }
                if (value == '\\' && index + 1 < body.Length) {
                    if (body[index + 1] == '\\' && braceDepth == 0 && environmentDepth == 0) {
                        row.Add(cell.ToString());
                        cell.Clear();
                        rows.Add(row.ToArray());
                        row = new List<string>();
                        index = SkipRowSpacing(body, index + 2) - 1;
                        continue;
                    }
                    cell.Append(value).Append(body[++index]);
                    continue;
                }
                if (value == '{') braceDepth++;
                else if (value == '}' && braceDepth > 0) braceDepth--;
                if (value == '&' && braceDepth == 0 && environmentDepth == 0) {
                    row.Add(cell.ToString());
                    cell.Clear();
                } else cell.Append(value);
            }
            row.Add(cell.ToString());
            // A line break after the last row doesn't start another one.
            if (rows.Count == 0 || row.Count > 1 || !string.IsNullOrWhiteSpace(row[0])) rows.Add(row.ToArray());
            return rows;
        }

        // A line break may carry a star and the extra space it wants, as in \\[4pt].
        private static int SkipRowSpacing(string body, int index) {
            if (index < body.Length && body[index] == '*') index++;
            int open = index;
            while (open < body.Length && char.IsWhiteSpace(body[open])) open++;
            int close = open < body.Length && body[open] == '[' ? body.IndexOf(']', open) : -1;
            return close > 0 && TryReadLength(body.Substring(open + 1, close - open - 1), out _) ? close + 1 : index;
        }

        private sealed class EnvironmentExpansionBudget {
            private int _remainingCells = MaximumEnvironmentCells;

            internal int ReserveCells(int rows, int columns) {
                long cellCount = (long)rows * columns;
                if (cellCount > _remainingCells) {
                    throw new OfficeMathParseException("DRAWING_MATH_ENVIRONMENT_CELLS",
                        "The mathematical environment cell limit was exceeded.");
                }
                _remainingCells -= (int)cellCount;
                return (int)cellCount;
            }
        }

        private static bool TryReadEnvironmentCommand(string text, int index, out bool begin, out string? name, out int next) {
            begin = MatchesCommand(text, index, "begin");
            name = null;
            next = index;
            if (!begin && !MatchesCommand(text, index, "end")) return false;
            int start = index + (begin ? 6 : 4);
            while (start < text.Length && char.IsWhiteSpace(text[start])) start++;
            int close = start < text.Length && text[start] == '{' ? text.IndexOf('}', start) : -1;
            if (close < 0) return false;
            name = text.Substring(start + 1, close - start - 1);
            next = close + 1;
            return true;
        }
    }

    /// <summary>A matrix without brackets of its own.</summary>
    private static OfficeMathExpression Grid(int rows, int columns, string alignment, IEnumerable<OfficeMathExpression> cells) =>
        OfficeMath.Create(OfficeMathKind.Matrix, children: cells, rowCount: rows, columnCount: columns).WithColumnAlignment(alignment);
}
