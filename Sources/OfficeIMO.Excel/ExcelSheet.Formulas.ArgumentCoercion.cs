namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// The kind of each argument of a function that takes single values: N for a number and T for text. Null when the
        /// function reads its arguments its own way. An argument marked * is left as it is.
        /// </summary>
        private static string? GetScalarArgumentKinds(string function) {
            switch (function) {
                case "ABS": case "SIGN": case "INT": case "SQRT": case "EXP": case "LN": case "LOG10": case "RADIANS": case "DEGREES":
                case "EVEN": case "ODD": case "FACT": case "CHAR":
                case "YEAR": case "MONTH": case "DAY": case "HOUR": case "MINUTE": case "SECOND": case "ISOWEEKNUM":
                    return "N";
                case "ROUND": case "ROUNDUP": case "ROUNDDOWN": case "TRUNC": case "MOD": case "CEILING": case "FLOOR": case "POWER": case "LOG":
                case "COMBIN": case "PERMUT": case "MROUND": case "WEEKDAY": case "WEEKNUM": case "EDATE": case "EOMONTH": case "DAYS":
                    return "NN";
                case "CEILING.MATH": case "FLOOR.MATH": case "DATE": case "TIME": case "YEARFRAC": case "DAYS360":
                    return "NNN";
                case "PMT": case "PV": case "FV": case "NPER":
                    return "NNNNN";
                case "LEN": case "UPPER": case "LOWER": case "PROPER": case "TRIM": case "CLEAN": case "CODE":
                    return "T";
                case "LEFT": case "RIGHT": case "REPT":
                    return "TN";
                case "MID":
                    return "TNN";
                case "SUBSTITUTE":
                    return "TTTN";
                case "WORKDAY.INTL":
                    return "NN**";
                default:
                    return IsTrigonometryFunction(function) ? "NN" : null;
            }
        }

        /// <summary>
        /// Calculates a function of single values that could not use its arguments as they are. An error is the result,
        /// text that spells a number, date or time is converted, and other text where a number belongs gives <c>#VALUE!</c>.
        /// </summary>
        private bool TryEvaluateCoercedCall(ExcelFormulaFunctionCallSyntax call, out FormulaArgumentValue result) {
            result = default;
            if (_formulaEvaluationGuardState?.Suspended != null || GetScalarArgumentKinds(call.UpperName) is not string kinds) return false;
            IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            if (tokens.Count > kinds.Length) return false;

            var scope = new FormulaLexicalScope(_formulaLexicalScope);
            var arguments = new string[tokens.Count];
            for (int index = 0; index < arguments.Length; index++) {
                arguments[index] = tokens[index];
                if (tokens[index].Length == 0 || kinds[index] == '*') continue;
                FormulaArgumentValue value = default;
                bool replaced = t_formulaArrayMode == FormulaArrayMode.Ordinary && TryIntersectRange(tokens[index], out value, out _);
                if (!replaced) {
                    _formulaReferenceError = default;
                    if (YieldsArray(tokens[index]) || !TryResolveFormulaArgument(tokens[index], out value)) return false;
                    if (_formulaReferenceError.IsError) value = _formulaReferenceError;
                    _formulaReferenceError = default;
                }
                if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache || !IsFinite(value.Number ?? 0d)) return false;
                if (value.IsError) { if (!result.IsError) result = value; continue; }
                if (kinds[index] == 'N' && value.HasValue && (!value.Number.HasValue || value.SourceCellKind == ExcelCellDataKind.Text)) {
                    FormulaArgumentValue number = ConvertFormulaValue(value);
                    if (number.IsError && MayBeNumberText(value.Text)) return false;
                    if (number.IsError) { if (!result.IsError) result = number; continue; }
                    value = number;
                    replaced = true;
                }
                if (!replaced) continue;
                arguments[index] = ElementNamePrefix + "c" + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
                scope.Bindings[arguments[index]] = new FormulaLexicalValue(value.AsScalarValue());
            }
            if (result.IsError) return true;
            // Evaluating the same arguments again would fail the same way.
            if (scope.Bindings.Count == 0) return false;
            FormulaLexicalScope? previous = _formulaLexicalScope;
            _formulaLexicalScope = scope;
            try {
                return TryEvaluateFormulaValueCore(call.Name + "(" + string.Join(",", arguments) + ")", out result) && !result.IsUnresolvedFormula;
            } finally {
                _formulaLexicalScope = previous;
            }
        }
    }
}
