namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateScalarMod(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 2) return false;
            FormulaArgumentValue number = default, divisor = default;
            if ((!string.IsNullOrWhiteSpace(tokens[0]) && !TryResolveFormulaValueArgument(tokens[0], out number)) || number.IsUnresolvedFormula
                || (!string.IsNullOrWhiteSpace(tokens[1]) && !TryResolveFormulaValueArgument(tokens[1], out divisor)) || divisor.IsUnresolvedFormula) return false;
            result = EvaluateModElement(number, divisor);
            return true;
        }

        private bool TryEvaluateArrayMod(string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 2
                || !TryReadModArrayOperand(tokens[0], depth, out FormulaArrayValue numbers)
                || !TryReadModArrayOperand(tokens[1], depth, out FormulaArrayValue divisors)) return false;

            int rows = Math.Max(numbers.Rows, divisors.Rows);
            int columns = Math.Max(numbers.Columns, divisors.Columns);
            if (!TryGetFormulaRangeCellCount(1, 1, rows, columns, out int count)) return false;
            var values = new FormulaArgumentValue[count];
            int index = 0;
            for (int row = 0; row < rows; row++) {
                int numberRow = numbers.Rows == 1 ? 0 : row;
                int divisorRow = divisors.Rows == 1 ? 0 : row;
                for (int col = 0; col < columns; col++) {
                    int numberCol = numbers.Columns == 1 ? 0 : col;
                    int divisorCol = divisors.Columns == 1 ? 0 : col;
                    values[index++] = numberRow < numbers.Rows && numberCol < numbers.Columns
                        && divisorRow < divisors.Rows && divisorCol < divisors.Columns
                        ? EvaluateModElement(numbers.Values[numberRow * numbers.Columns + numberCol],
                            divisors.Values[divisorRow * divisors.Columns + divisorCol])
                        : FormulaArgumentValue.Error("#N/A");
                }
            }

            array = new FormulaArrayValue(rows, columns, values, isScalarArgument: numbers.IsScalarArgument && divisors.IsScalarArgument);
            return true;
        }

        private bool TryReadModArrayOperand(string token, int depth, out FormulaArrayValue value) {
            if (string.IsNullOrWhiteSpace(token)) {
                value = new FormulaArrayValue(1, 1, new FormulaArgumentValue[1], isScalarArgument: true);
                return true;
            }
            return TryEvaluateArrayValue(token, depth + 1, out value, preserveScalarValue: true);
        }

        private static FormulaArgumentValue EvaluateModElement(FormulaArgumentValue number, FormulaArgumentValue divisor) {
            if (number.IsError) return number;
            if (!ScalarFormulaParser.TryNumber(number, out double n)) return FormulaArgumentValue.Error("#VALUE!");
            if (divisor.IsError) return divisor;
            if (!ScalarFormulaParser.TryNumber(divisor, out double d)) return FormulaArgumentValue.Error("#VALUE!");
            if (d == 0) return FormulaArgumentValue.Error("#DIV/0!");
            // Excel stops accepting MOD once the absolute binary64 quotient reaches this inclusive threshold.
            const double maxQuotient = 1_125_900_000_000d;
            if (Math.Abs(n / d) >= maxQuotient) return FormulaArgumentValue.Error("#NUM!");
            double remainder = n % d;
            if (remainder != 0 && (remainder < 0) != (d < 0)) remainder += d;
            return FormulaArgumentValue.FromNumber(remainder == d ? 0 : remainder);
        }
    }
}
