using System.Security.Cryptography;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Counts the random numbers and clock times formulas read on this thread, so a caller can tell a result that holds for one calculation only.</summary>
        [ThreadStatic]
        private static int s_changingValuesRead;

        /// <summary>Counts the formula cells without a saved result that formulas read on this thread. Such a cell reads as blank, which is not its value.</summary>
        [ThreadStatic]
        private static int s_missingResultsRead;

        // Keep all bounds and results inside the consecutive exact integer range of double.
        // Rejection sampling avoids modulo bias without floating-point range scaling.
        private bool TryEvaluateRandomBetweenValue(string args, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count != 2 || tokens.Any(string.IsNullOrWhiteSpace)
                || !TryResolveFormulaValueArgument(tokens[0], out FormulaArgumentValue lower)
                || !TryResolveFormulaValueArgument(tokens[1], out FormulaArgumentValue upper)) return false;
            if (lower.IsError) { result = lower; return true; }
            if (upper.IsError) { result = upper; return true; }
            if (!IsFiniteFormulaNumber(lower) || !IsFiniteFormulaNumber(upper)) return false;
            double first = lower.Number!.Value, last = upper.Number!.Value;
            const double maximumExactInteger = 9007199254740991d; // 2^53 - 1
            if (first < -maximumExactInteger || first > maximumExactInteger
                || last < -maximumExactInteger || last > maximumExactInteger) return false;
            if (first > last) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            first = Math.Ceiling(first);
            last = Math.Floor(last);
            // Empty integer intervals have different native Numbers and Excel
            // results. Leave their caches intact under this bounded evaluator.
            if (first > last) return false;
            double number = first;
            if (first != last) {
                s_changingValuesRead++;
                using var generator = RandomNumberGenerator.Create();
                number = NextFormulaRandomInteger(generator, new byte[8], first, last);
            }
            result = new FormulaArgumentValue(number, InvariantNumberText.Get(number));
            return true;
        }

        private static bool TryEvaluateRandomFraction(string args, out FormulaArgumentValue result) {
            result = default;
            if (!string.IsNullOrWhiteSpace(args)) return false;
            s_changingValuesRead++;
            using var generator = RandomNumberGenerator.Create();
            result = FormulaArgumentValue.FromNumber(NextFormulaRandomFraction(generator, new byte[8]));
            return true;
        }

        private bool TryEvaluateRandomArray(IReadOnlyList<string> tokens, out FormulaArrayValue array) {
            array = null!;
            if (tokens.Count > 5) return false;
            Span<double> numbers = stackalloc double[] { 1, 1, 0, 1 };
            for (int index = 0; index < Math.Min(tokens.Count, numbers.Length); index++) {
                if (string.IsNullOrWhiteSpace(tokens[index])) continue;
                if (!TryFinancialScalar(tokens[index], out numbers[index], out FormulaArgumentValue error)) return false;
                if (error.IsError) {
                    array = ArrayError(error.ErrorCode!);
                    return true;
                }
            }
            bool whole = false;
            if (tokens.Count == 5 && !string.IsNullOrWhiteSpace(tokens[4])) {
                if (!TryResolveFormulaArgument(tokens[4], out FormulaArgumentValue flag) || flag.IsUnresolvedFormula) return false;
                if (flag.IsError || flag.HasValue && !flag.Number.HasValue && !bool.TryParse(flag.Text, out whole)) {
                    array = ArrayError(flag.ErrorCode ?? "#VALUE!");
                    return true;
                }
                if (flag.Number is double flagNumber) whole = flagNumber != 0;
            }

            double rows = numbers[0], columns = numbers[1], first = numbers[2], last = numbers[3];
            if (rows < 0 || columns < 0 || first > last
                || whole && (first != Math.Truncate(first) || last != Math.Truncate(last))) {
                array = ArrayError("#VALUE!");
                return true;
            }
            rows = Math.Truncate(rows);
            columns = Math.Truncate(columns);
            if (rows == 0 || columns == 0) {
                array = ArrayError("#CALC!");
                return true;
            }
            if (rows > ExcelA1.MaxRows || columns > ExcelA1.MaxColumns || rows * columns > MaxFormulaArrayCells) return false;

            var values = new FormulaArgumentValue[(int)(rows * columns)];
            double step = whole ? GetRandomArrayIntegerStep(first, last) : 1;
            double firstIndex = whole ? Math.Ceiling(first / step) : first;
            double lastIndex = whole ? Math.Floor(last / step) : last;
            if (firstIndex == lastIndex) {
                for (int index = 0; index < values.Length; index++) values[index] = FormulaArgumentValue.FromNumber(firstIndex * step);
            } else {
                s_changingValuesRead++;
                using var generator = RandomNumberGenerator.Create();
                byte[] sample = new byte[8];
                for (int index = 0; index < values.Length; index++) {
                    double number = whole ? NextFormulaRandomInteger(generator, sample, firstIndex, lastIndex) * step
                        : InterpolateRandomBounds(first, last, NextFormulaRandomFraction(generator, sample));
                    values[index] = FormulaArgumentValue.FromNumber(number);
                }
            }
            array = new FormulaArrayValue((int)rows, (int)columns, values);
            return true;
        }

        private static double GetRandomArrayIntegerStep(double first, double last) {
            double maximumMagnitude = Math.Max(Math.Abs(first), Math.Abs(last));
            // Excel samples whole RANDARRAY values at the spacing of the largest
            // magnitude in the interval when consecutive integers are unrepresentable.
            long bits = BitConverter.DoubleToInt64Bits(maximumMagnitude);
            int exponent = (int)(bits >> 52) - 1023;
            return exponent > 52 ? Math.Pow(2, exponent - 52) : 1;
        }

        private static double NextFormulaRandomFraction(RandomNumberGenerator generator, byte[] sample) {
            generator.GetBytes(sample);
            return (BitConverter.ToUInt64(sample, 0) >> 11) * (1d / 9007199254740992d);
        }

        private static double NextFormulaRandomInteger(RandomNumberGenerator generator, byte[] sample, double first, double last) {
            ulong count = (ulong)((long)last - (long)first + 1);
            // Rejection sampling leaves a multiple of count possible outcomes.
            ulong threshold = unchecked(0UL - count) % count;
            ulong bits;
            do {
                generator.GetBytes(sample);
                bits = BitConverter.ToUInt64(sample, 0);
            } while (bits < threshold);
            return (long)first + (long)(bits % count);
        }

        private static double InterpolateRandomBounds(double first, double last, double sample) {
            double width = last - first;
            return IsFinite(width) ? first + width * sample : first * (1 - sample) + last * sample;
        }
    }
}
