namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsInformationProjection(string function) =>
            function is "N" or "ERROR.TYPE" or "ISEVEN" or "ISODD" or "ISNONTEXT";

        private bool TryEvaluateInformationValue(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            if (function == "ISNONTEXT" && SplitFormulaArguments(arguments) is { Count: 1 } single
                && t_formulaArrayMode == FormulaArrayMode.Ordinary
                && TryIntersectRange(single[0], out FormulaArgumentValue intersected, out bool isRange) | isRange) {
                result = ProjectInformationValue(function, intersected);
                return !intersected.IsUnresolvedFormula && !intersected.IsUnevaluatedFormulaCache;
            }
            if (function == "N" && t_formulaArrayMode == FormulaArrayMode.Ordinary && TrySelectSeveralValues(arguments, out FormulaLookupSource selected)
                && !selected.IsReference) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (!TryReadInformationOperand(arguments, 0, out string operand, out FormulaArrayValue value)) return false;
            if (function != "TYPE") {
                result = ProjectInformationValue(function, value.First);
                return value.Length == 1 || t_formulaArrayMode == FormulaArrayMode.Ordinary;
            }

            FormulaArgumentValue first = value.First;
            bool array = value.Length > 1 || operand.StartsWith("{", StringComparison.Ordinal);
            if (!array && !first.IsError && !value.IsScalarArgument
                && ExcelFormulaExpressionParser.TryParseFunctionCall(operand, out ExcelFormulaFunctionCallSyntax? call)) {
                array = ExcelFormulaCapabilities.IsArrayFunction(GetArrayFunctionName(call!.Name));
            }
            double type = array ? 64 : first.IsError ? 16 : first.IsBoolean ? 4 : IsInformationText(first) ? 2 : 1;
            result = FormulaArgumentValue.FromNumber(type);
            return true;
        }

        private bool TryEvaluateInformationArray(string function, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            if (function == "N" && TrySelectSeveralValues(arguments, out FormulaLookupSource selected) && selected.IsReference) {
                // N reads the first cell of the row or column that INDEX selects.
                array = new FormulaArrayValue(1, 1, new[] { ProjectInformationValue(function, selected[0]) }, isScalarArgument: true);
                return !selected[0].IsUnresolvedFormula && !selected[0].IsUnevaluatedFormulaCache;
            }
            if (!TryReadInformationOperand(arguments, depth, out _, out FormulaArrayValue input)) return false;
            var results = new FormulaArgumentValue[input.Length];
            for (int i = 0; i < results.Length; i++) results[i] = ProjectInformationValue(function, input.Values[i]);
            array = new FormulaArrayValue(input.Rows, input.Columns, results, isScalarArgument: input.IsScalarArgument);
            return true;
        }

        /// <summary>Finds the whole row, column or block that an INDEX call with single positions selects.</summary>
        private bool TrySelectSeveralValues(string arguments, out FormulaLookupSource selected) {
            selected = null!;
            return ExcelFormulaExpressionParser.TryParseFunctionCall(arguments, out ExcelFormulaFunctionCallSyntax? call) && call!.UpperName == "INDEX"
                && !SplitFormulaArguments(call.Arguments, preserveEmpty: true).Skip(1).Any(IsPositionList)
                && TrySelectIndexSource(call.Arguments, out selected) && selected.Count > 1;
        }

        private bool TryReadInformationOperand(string arguments, int depth, out string operand, out FormulaArrayValue input) {
            input = null!;
            operand = string.Empty;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments);
            if (tokens.Count != 1) return false;
            operand = tokens[0];
            return TryEvaluateArrayValue(operand, depth + 1, out input, preserveScalarValue: true)
                && !input.StoredValues.Any(value => value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache);
        }

        private static FormulaArgumentValue ProjectInformationValue(string function, FormulaArgumentValue value) {
            if (function == "ERROR.TYPE") {
                int code = value.ErrorCode?.ToUpperInvariant() switch {
                    "#NULL!" => 1,
                    "#DIV/0!" => 2,
                    "#VALUE!" => 3,
                    "#REF!" => 4,
                    "#NAME?" => 5,
                    "#NUM!" => 6,
                    "#N/A" => 7,
                    "#GETTING_DATA" => 8,
                    "#SPILL!" => 9,
                    "#CALC!" => 14,
                    _ => 0
                };
                return code == 0 ? FormulaArgumentValue.Error("#N/A") : FormulaArgumentValue.FromNumber(code);
            }

            if (function == "ISNONTEXT") return FormulaArgumentValue.Boolean(!IsInformationText(value));
            if (value.IsError) return value;
            if (function == "N") return FormulaArgumentValue.FromNumber(IsInformationText(value) ? 0 : value.Number.GetValueOrDefault());

            if (value.IsBoolean) return FormulaArgumentValue.Error("#VALUE!");
            double number = value.Number.GetValueOrDefault();
            if (IsInformationText(value) && !TryParseValueFunctionNumber(value.Text ?? string.Empty, out number))
                return FormulaArgumentValue.Error("#VALUE!");
            bool even = Math.Truncate(number) % 2 == 0;
            return FormulaArgumentValue.Boolean(function == "ISEVEN" ? even : !even);
        }

        private static bool IsInformationText(FormulaArgumentValue value) =>
            value.SourceCellKind == ExcelCellDataKind.Text || value.Text != null && !value.Number.HasValue && !value.IsError;
    }
}
