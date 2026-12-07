using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int LegacyFormulaCodePage = 1252;

        private static bool IsLegacyCharacterFunction(string function) => function is "CHAR" or "CODE";

        private bool TryEvaluateLegacyCharacter(string function, IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 1
                || !TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            result = EvaluateLegacyCharacter(function, value);
            return true;
        }

        private bool TryEvaluateLegacyCharacterArray(string function, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1 || !TryEvaluateArrayValue(tokens[0], depth + 1, out FormulaArrayValue input, preserveScalarValue: true)) return false;
            var values = new FormulaArgumentValue[input.Values.Length];
            for (int index = 0; index < values.Length; index++) values[index] = EvaluateLegacyCharacter(function, input.Values[index]);
            array = new FormulaArrayValue(input.Rows, input.Columns, values, isScalarArgument: input.IsScalarArgument);
            return true;
        }

        private static FormulaArgumentValue EvaluateLegacyCharacter(string function, FormulaArgumentValue value) {
            if (value.IsError) return value;
            if (function == "CHAR") {
                if (!TryGetUnicodeScalarArgument(value, out double code)) return FormulaArgumentValue.Error("#VALUE!");
                code = Math.Truncate(code);
                return code < 1 || code > byte.MaxValue ? FormulaArgumentValue.Error("#VALUE!")
                    : new FormulaArgumentValue(null, OfficeLegacySingleByteEncoding.DecodeByte((byte)code, LegacyFormulaCodePage).ToString());
            }

            string text = FormulaValueToText(value);
            if (text.Length == 0) return FormulaArgumentValue.Error("#VALUE!");
            if (text[0] < 128) return FormulaArgumentValue.FromNumber(text[0]);
            string first = text.Substring(0, char.IsSurrogatePair(text, 0) ? 2 : 1);
            return FormulaArgumentValue.FromNumber(LegacyCharacterEncoding.Value.GetBytes(first)[0]);
        }

        private static class LegacyCharacterEncoding {
            // XLSX has no stored formula code page. Use the verified Windows ANSI profile across hosts.
            internal static readonly Encoding Value = CodePagesEncodingProvider.Instance.GetEncoding(LegacyFormulaCodePage)!;
        }
    }
}
