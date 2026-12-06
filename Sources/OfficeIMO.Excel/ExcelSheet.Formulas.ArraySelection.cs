using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateArraySlice(IReadOnlyList<string> args, bool take, int depth, out FormulaArrayValue array) {
            array = null!;
            if (args.Count < 2 || args.Count > 3 || string.IsNullOrWhiteSpace(args[0])
                || !TryEvaluateArrayValue(args[0], depth + 1, out FormulaArrayValue input)) return false;
            if (input.Values.Length == 1 && input.Values[0].IsError) {
                array = input;
                return true;
            }
            if (!TryReadSliceCount(args[1], out double? rows, out string? rowError)
                || !TryReadSliceCount(args.Count == 3 ? args[2] : null, out double? columns, out string? columnError)) {
                return false;
            }

            string? error = rowError ?? columnError;
            if (error != null) {
                array = ArrayError(error);
                return true;
            }

            var (top, height) = GetArraySlice(input.Rows, rows, take);
            var (left, width) = GetArraySlice(input.Columns, columns, take);
            if (height == 0 || width == 0) {
                array = ArrayError("#CALC!");
                return true;
            }

            var values = new FormulaArgumentValue[height * width];
            for (int row = 0; row < height; row++) {
                int source = (row + top) * input.Columns + left;
                for (int column = 0; column < width; column++)
                    values[row * width + column] = NormalizeArrayOutput(input.Values[source + column]);
            }
            array = new FormulaArrayValue(height, width, values);
            return true;
        }

        private bool TryReadSliceCount(string? expression, out double? count, out string? error) {
            count = null;
            error = null;
            if (string.IsNullOrWhiteSpace(expression)) return true;
            if (!TryResolveFormulaValueArgument(expression!, out FormulaArgumentValue value)
                || value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
            error = value.ErrorCode;
            if (error != null) return true;
            if (TryCoerceArraySelectionNumber(value, out double number)) count = Math.Truncate(number);
            else error = "#VALUE!";
            return true;
        }

        private static (int Start, int Length) GetArraySlice(int size, double? count, bool take) {
            if (!count.HasValue) return (0, size);
            int magnitude = (int)Math.Min(Math.Abs(count.Value), size);
            if (take) return (count.Value < 0 ? size - magnitude : 0, magnitude);
            return (count.Value < 0 ? 0 : magnitude, size - magnitude);
        }

        private bool TryEvaluateArraySelection(IReadOnlyList<string> args, bool byColumns, int depth, out FormulaArrayValue array) {
            array = null!;
            if (args.Count < 2 || args.Count > 255 || string.IsNullOrWhiteSpace(args[0])
                || !TryEvaluateArrayValue(args[0], depth + 1, out FormulaArrayValue input)) return false;

            if (input.Values.Length == 1 && input.Values[0].IsError) {
                array = input;
                return true;
            }

            int vectorCount = byColumns ? input.Columns : input.Rows;
            int vectorLength = byColumns ? input.Rows : input.Columns;
            var selected = new List<int>(args.Count - 1);
            for (int i = 1; i < args.Count; i++) {
                if (string.IsNullOrWhiteSpace(args[i])) {
                    array = ArrayError("#VALUE!");
                    return true;
                }
                if (!TryEvaluateArrayValue(args[i], depth + 1, out FormulaArrayValue indices)) return false;
                if (indices.Rows > 1 && indices.Columns > 1) {
                    array = ArrayError("#VALUE!");
                    return true;
                }
                bool literalArray = args[i].TrimStart().StartsWith("{", StringComparison.Ordinal);
                foreach (FormulaArgumentValue value in indices.Values) {
                    if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
                    if (value.IsError) {
                        array = ArrayError(value.ErrorCode!);
                        return true;
                    }
                    if ((literalArray && (!value.Number.HasValue || value.IsBoolean))
                        || !TryCoerceArraySelectionNumber(value, out double number)) {
                        array = ArrayError("#VALUE!");
                        return true;
                    }
                    number = Math.Truncate(number);
                    if (number == 0 || Math.Abs(number) > vectorCount) {
                        array = ArrayError("#VALUE!");
                        return true;
                    }
                    if ((long)(selected.Count + 1) * vectorLength > MaxResolvedFormulaRangeCells) return false;
                    selected.Add(number < 0 ? vectorCount + (int)number : (int)number - 1);
                }
            }

            array = SelectArrayVectors(input, selected, byColumns);
            return true;
        }

        private static bool TryCoerceArraySelectionNumber(FormulaArgumentValue value, out double number) {
            number = value.Number.GetValueOrDefault();
            return (value.Number.HasValue || !value.HasValue || OfficeRoundTripText.TryParse(value.Text,
                    NumberStyles.Float, CultureInfo.InvariantCulture, out number))
                && !double.IsInfinity(number) && !double.IsNaN(number);
        }
    }
}
