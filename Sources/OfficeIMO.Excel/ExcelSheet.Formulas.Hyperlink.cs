namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Reads the link of a cell whose formula is a HYPERLINK call. The target can be put together from other cells;
        /// their saved values are used and nothing is recalculated. Null when there is no such call, or no known target
        /// because it needs a calculation or a formula saved without a result, takes a random number or depends on the time of reading.
        /// </summary>
        internal ExcelHyperlinkInfo? ReadHyperlinkFormula(int row, int column, string? formula) {
            if (formula == null || formula.IndexOf("HYPERLINK", StringComparison.OrdinalIgnoreCase) < 0
                || !ExcelFormulaExpressionParser.TryParseFunctionCall(formula.Trim().TrimStart('='), out ExcelFormulaFunctionCallSyntax? call)
                || call!.UpperName != "HYPERLINK") return null;
            IReadOnlyList<string> arguments = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            if (arguments.Count is < 1 or > 2 || string.IsNullOrWhiteSpace(arguments[0])) return null;

            string? target = Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                string? previousReference = _formulaEvaluationCellReference;
                _formulaEvaluationCellReference = ExcelA1.CellReference(row, column);
                int changingValuesRead = s_changingValuesRead, missingResultsRead = s_missingResultsRead;
                try {
                    return TryResolveFormulaArgument(arguments[0], out FormulaArgumentValue value) && value.HasValue && !value.IsError
                        && !value.IsUnresolvedFormula && s_changingValuesRead == changingValuesRead
                        && s_missingResultsRead == missingResultsRead ? FormulaValueToText(value).Trim() : null;
                } finally {
                    _formulaEvaluationCellReference = previousReference;
                }
            });
            if (string.IsNullOrEmpty(target) || target == "#") return null;
            bool local = target![0] == '#';
            return new ExcelHyperlinkInfo { IsExternal = !local, Target = local ? target.Substring(1) : target };
        }

        /// <summary>Calculates the display value of a HYPERLINK formula.</summary>
        private bool TryEvaluateHyperlink(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count is < 1 or > 2) return false;
            FormulaArgumentValue target = default;
            if (!string.IsNullOrWhiteSpace(tokens[0])
                && (!TryResolveFormulaArgument(tokens[0], out target) || target.IsUnresolvedFormula || target.IsUnevaluatedFormulaCache
                    || HasReadUnevaluatedReferenceMetadataOperand())) return false;
            if (target.IsError) { result = target; return true; }
            string location = FormulaValueToText(target);
            if (location.Length > 255) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (tokens.Count == 1) {
                result = new FormulaArgumentValue(null, location);
                return true;
            }
            FormulaArgumentValue label = default;
            if (!string.IsNullOrWhiteSpace(tokens[1])
                && (!TryResolveFormulaArgument(tokens[1], out label) || label.IsUnresolvedFormula || label.IsUnevaluatedFormulaCache
                    || HasReadUnevaluatedReferenceMetadataOperand())) return false;
            result = label.HasValue ? label.AsScalarValue() : FormulaArgumentValue.FromNumber(0);
            return true;
        }
    }
}
