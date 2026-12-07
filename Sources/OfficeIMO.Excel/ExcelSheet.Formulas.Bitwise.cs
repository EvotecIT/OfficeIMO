namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsBitwiseFunction(string function) => function is "BITAND" or "BITOR" or "BITXOR" or "BITLSHIFT" or "BITRSHIFT";

        private bool TryEvaluateBitwiseFunction(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 2) return false;
            if (!TryFinancialScalar(tokens[0], out double first, out result) || result.IsError) return result.IsError;
            if (!TryFinancialScalar(tokens[1], out double second, out result) || result.IsError) return result.IsError;

            const ulong max = (1UL << 48) - 1;
            bool shifting = function is "BITLSHIFT" or "BITRSHIFT";
            if (shifting) second = Math.Truncate(second);
            if (first < 0 || first > max || first != Math.Truncate(first) || second != Math.Truncate(second)
                || (shifting ? Math.Abs(second) > 53 : second < 0 || second > max)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            ulong number = (ulong)first;
            ulong value;
            if (shifting) {
                int shift = (int)second;
                if (function == "BITRSHIFT") shift = -shift;
                // Excel yields zero for effective left shifts 49–53, including nonzero inputs.
                if (shift >= 49) {
                    result = FormulaArgumentValue.FromNumber(0);
                    return true;
                }
                if (shift >= 0 && number > (max >> shift)) {
                    result = FormulaArgumentValue.Error("#NUM!");
                    return true;
                }
                value = shift < 0 ? number >> -shift : number << shift;
            } else {
                ulong other = (ulong)second;
                value = function switch {
                    "BITAND" => number & other,
                    "BITOR" => number | other,
                    _ => number ^ other
                };
            }
            result = FormulaArgumentValue.FromNumber(value);
            return true;
        }
    }
}
