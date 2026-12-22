using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateErrorFallback(string function, string args, out double result) {
            result = 0;
            bool success = function == "IFNA"
                ? TryEvaluateIfNaValue(args, out FormulaArgumentValue value)
                : TryEvaluateIfErrorValue(args, out value);
            if (!success || !value.Number.HasValue) {
                return false;
            }

            result = value.Number.Value;
            return true;
        }

        private bool TryEvaluateIf(string args, out double result) {
            result = 0;
            if (!TryEvaluateIfValue(args, out FormulaArgumentValue value)) return false;
            value = NormalizeLookupResult(value);
            if (!value.Number.HasValue) return false;

            result = value.Number.Value;
            return true;
        }

        private bool TryEvaluateIfErrorValue(string args, out FormulaArgumentValue result) {
            return TryEvaluateErrorFallbackValue(args, _ => true, out result);
        }

        private bool TryEvaluateIfNaValue(string args, out FormulaArgumentValue result) {
            return TryEvaluateErrorFallbackValue(args, errorCode => string.Equals(errorCode, "#N/A", StringComparison.OrdinalIgnoreCase), out result);
        }

        private bool TryEvaluateErrorFallbackValue(string args, Func<string, bool> shouldUseFallback, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count != 2) {
                return false;
            }

            if (!TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue candidate)
                || candidate.IsUnresolvedFormula) {
                // Only a successfully evaluated typed error activates the fallback.
                return false;
            }

            if (!candidate.IsError || !shouldUseFallback(candidate.ErrorCode ?? "#VALUE!")) {
                result = candidate.AsScalarValue();
                return true;
            }

            if (!TryResolveFormulaBranchArgument(tokens[1], out result)) return false;
            result = result.AsScalarValue();
            return true;
        }

        // Numeric operands coerce blank references; selected branches preserve
        // their types until their consumer applies its own conversion.
        private bool TryResolveFormulaValueArgument(string token, out FormulaArgumentValue result) {
            if (!TryResolveFormulaBranchArgument(token, out result)) return false;
            result = NormalizeLookupResult(result);
            return true;
        }

        private bool TryResolveFormulaBranchArgument(string token, out FormulaArgumentValue result) {
            // An omitted branch is an empty value: zero as a number and nothing as text.
            if (string.IsNullOrWhiteSpace(token)) { result = default(FormulaArgumentValue).AsReferencedValue(); return true; }
            return TryResolveFormulaArgument(token, out result) && !result.IsUnresolvedFormula;
        }

        private bool TryEvaluateIfValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count < 2 || tokens.Count > 3
                || !TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue operand) || operand.IsUnresolvedFormula) return false;
            FormulaArgumentValue condition = CoerceIfCondition(operand);
            if (condition.IsError) { result = condition; return true; }
            bool conditionMet = condition.Number!.Value != 0;
            if (!conditionMet && tokens.Count == 2) { result = FormulaArgumentValue.Boolean(false); return true; }
            if (!TryResolveFormulaBranchArgument(tokens[conditionMet ? 1 : 2], out result)) {
                return false;
            }

            return true;
        }

        private bool TryEvaluateIfsValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count < 2 || tokens.Count % 2 != 0) {
                return false;
            }

            for (int index = 0; index < tokens.Count; index += 2) {
                if (!TryEvaluateCondition(tokens[index], out bool condition, out FormulaArgumentValue error)) {
                    return false;
                }
                if (error.IsError) { result = error; return true; }

                if (!condition) {
                    continue;
                }

                return TryResolveFormulaBranchArgument(tokens[index + 1], out result);
            }

            return false;
        }

        private bool TryEvaluateSwitchValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count < 3) {
                return false;
            }

            if (!TryResolveFormulaValueArgument(tokens[0], out FormulaArgumentValue expression)) {
                return false;
            }

            int pairEnd = tokens.Count;
            if (expression.IsError) { result = expression; return true; }
            bool hasDefault = tokens.Count % 2 == 0;
            if (hasDefault) {
                pairEnd--;
            }

            for (int index = 1; index < pairEnd; index += 2) {
                if (!TryResolveFormulaValueArgument(tokens[index], out FormulaArgumentValue candidate)) {
                    return false;
                }

                if (candidate.IsError) { result = candidate; return true; }
                if (!FormulaValuesEqual(expression, candidate)) {
                    continue;
                }

                return TryResolveFormulaBranchArgument(tokens[index + 1], out result);
            }

            return hasDefault
                && TryResolveFormulaBranchArgument(tokens[tokens.Count - 1], out result);
        }

        private bool TryEvaluateChooseValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count < 2 || !TryGetLookupIntegerArgument(tokens[0], out int index, out FormulaArgumentValue error)) {
                return false;
            }
            if (error.IsError) { result = error; return true; }

            if (index < 1 || index >= tokens.Count) {
                return false;
            }

            return TryResolveFormulaBranchArgument(tokens[index], out result);
        }

        private bool TryEvaluateInfoFunction(string function, string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args);
            if (function == "ISFORMULA") {
                if (tokens.Count != 1) return false;
                if (!TryResolveFormulaReferenceArgument(tokens[0], out ExcelSheet referenceSheet, out int referenceRow, out int referenceColumn))
                    return _formulaReferenceError.IsError;

                bool isFormula = referenceSheet.HasFormulaCell(referenceRow, referenceColumn);
                result = FormulaArgumentValue.Boolean(isFormula);
                return true;
            }

            if (tokens.Count != 1
                || !TryResolveInfoArgument(tokens[0], out FormulaArgumentValue value)
                || value.IsUnresolvedFormula) {
                return false;
            }

            bool matches;
            switch (function) {
                case "ISBLANK":
                    matches = !value.HasValue || TryGetLexicalValue(tokens[0], out FormulaLexicalValue binding) && binding.IsOmitted;
                    break;
                case "ISNUMBER":
                    matches = value.IsNumericAggregateValue && !value.IsBoolean;
                    break;
                case "ISTEXT":
                    matches = value.SourceCellKind == ExcelCellDataKind.Text || (value.Text != null && !value.Number.HasValue && !value.IsError);
                    break;
                case "ISLOGICAL":
                    matches = value.IsBoolean;
                    break;
                case "ISERROR":
                    matches = value.IsError;
                    break;
                case "ISERR":
                    matches = value.IsError && !string.Equals(value.ErrorCode, "#N/A", StringComparison.OrdinalIgnoreCase);
                    break;
                case "ISNA":
                    matches = value.IsError && string.Equals(value.ErrorCode, "#N/A", StringComparison.OrdinalIgnoreCase);
                    break;
                default:
                    return false;
            }

            result = FormulaArgumentValue.Boolean(matches);
            return true;
        }

        private bool TryEvaluateReferenceShapeFunction(string function, string args, out double result) {
            result = 0;
            if ((function == "ROW" || function == "COLUMN") && string.IsNullOrWhiteSpace(args)) {
                if (_formulaEvaluationCellReference == null
                    || !TryParseCellReference(_formulaEvaluationCellReference, out int ownRow, out int ownColumn)) return false;
                result = function == "ROW" ? ownRow : ownColumn;
                return true;
            }
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count != 1) {
                return false;
            }

            if (function == "ROW" || function == "COLUMN") {
                if (!TryResolveFormulaReferenceArgument(tokens[0], out _, out int row, out int column)) {
                    return _formulaReferenceError.IsError;
                }

                result = function == "ROW" ? row : column;
                return true;
            }

            if (_formulaLexicalScope != null && TryGetLexicalValue(tokens[0], out FormulaLexicalValue lexical)
                && !lexical.Reference.HasValue) {
                if (lexical.Array != null) result = function == "ROWS" ? lexical.Array.Rows : lexical.Array.Columns;
                else if (lexical.Scalar.IsError) _formulaReferenceError = lexical.Scalar;
                else result = 1;
                return true;
            }

            if (!TryResolveFormulaRangeReference(tokens[0], out _, out int r1, out int c1, out int r2, out int c2)) {
                if (_formulaReferenceError.IsError) return true;
                // Scalar literals have one row and one column. Do not turn an
                // unresolved reference or unsupported array into a scalar value.
                string literal = tokens[0].Trim();
                if (literal.StartsWith("{", StringComparison.Ordinal) || IsConditionalArrayCall(literal)
                    || IsSupportedArrayCall(literal) || YieldsArray(literal)) {
                    if (!TryEvaluateArrayValue(literal, 0, out FormulaArrayValue array, preserveScalarValue: true)
                        || _formulaEvaluationDepthFrames?.Count > 0
                        && _formulaEvaluationDepthFrames.Peek().UsedUnevaluatedFormulaCache) return false;
                    if (array.IsScalarArgument && array.First.IsError
                        && array.First.SourceCellKind != ExcelCellDataKind.Error)
                        _formulaReferenceError = array.First;
                    else result = function == "ROWS" ? array.Rows : array.Columns;
                    return true;
                }
                if (!ExcelFormulaExpressionParser.TryParseTextLiteral(literal, out _)
                    && !(OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                        && !double.IsNaN(number) && !double.IsInfinity(number))
                    && !literal.Equals("TRUE", StringComparison.OrdinalIgnoreCase)
                    && !literal.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return false;
                result = 1;
                return true;
            }

            result = function == "ROWS"
                ? r2 - r1 + 1
                : c2 - c1 + 1;
            return result > 0;
        }

        private bool TryGetFormulaTextArgument(string token, out string formulaText) {
            formulaText = string.Empty;
            if (!TryResolveFormulaReferenceArgument(token, out ExcelSheet referenceSheet, out int row, out int column)) {
                return false;
            }

            ExcelFormulaCell cell = referenceSheet.GetFormulaCell(row, column);
            formulaText = !cell.HasFormula
                ? string.Empty
                : referenceSheet.ResolveCellFormulaText(
                    cell,
                    cell.FormulaKind == ExcelFormulaKind.Shared && string.IsNullOrEmpty(cell.FormulaText)
                        ? GetFormulaEvaluationSharedDefinitions(referenceSheet)
                        : null);
            return formulaText.Length > 0;
        }

        private bool TryResolveInfoArgument(string token, out FormulaArgumentValue value) {
            return TryResolveFormulaArgument(token, out value) && !value.IsUnresolvedFormula;
        }

        private bool TryEvaluateFormulaOrNumeric(string token, out double result) {
            if (TryResolveFormulaValueArgument(token, out FormulaArgumentValue value) && value.Number.HasValue) {
                result = value.Number.Value;
                return true;
            }

            result = 0;
            return false;
        }

        /// <summary>
        /// Calculates AND or OR. Unlike IF and IFS these read every argument, so an error in any of them is the result.
        /// </summary>
        private bool TryEvaluateLogical(string args, bool useAnd, out bool result) {
            result = useAnd;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count == 0 || tokens.Count == 1 && string.IsNullOrWhiteSpace(tokens[0])) {
                return false;
            }

            bool hasLogical = false;
            foreach (string token in tokens) {
                if (string.IsNullOrWhiteSpace(token)) {
                    // An omitted argument is FALSE.
                    hasLogical = true;
                    if (useAnd) result = false;
                    continue;
                }
                if (YieldsArray(token)) {
                    if (!TryEvaluateLogicalValues(token, useAnd, ref hasLogical, ref result)) return false;
                    if (_formulaReferenceError.IsError) return true;
                    continue;
                }
                if (!TryResolveFormulaArgument(token, out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
                if (value.IsError) { _formulaReferenceError = value; return true; }
                // A referenced empty or text cell is ignored, as it is inside a range.
                if (value.SourceCellKind == ExcelCellDataKind.Text
                    || !value.HasValue && value.SourceCellKind == ExcelCellDataKind.Blank) continue;
                double? number = value.Number;
                if (!number.HasValue) {
                    // An omitted value, as in IFERROR(A1,), is FALSE. Text in the argument has to read as a logical value.
                    if (value.Text == null) number = 0d;
                    else if (value.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) number = 1d;
                    else if (value.Text.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) number = 0d;
                    else { _formulaReferenceError = FormulaArgumentValue.Error("#VALUE!"); return true; }
                }
                hasLogical = true;
                if (number.Value != 0d != useAnd) result = !useAnd;
            }

            if (!hasLogical) _formulaReferenceError = FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        /// <summary>
        /// Reads AND or OR's array argument. Text and blank elements are ignored; <paramref name="hasLogical"/> is set when
        /// a logical or numeric one remains, and <paramref name="result"/> changes when one of them settles it.
        /// </summary>
        private bool TryEvaluateLogicalValues(string token, bool useAnd, ref bool hasLogical, ref bool result) {
            if (!TryResolveFormulaRange(token, out IReadOnlyList<FormulaArgumentValue> values)) return false;
            if (_formulaReferenceError.IsError) return true;
            foreach (FormulaArgumentValue value in GetStoredValues(values)) {
                if (value.IsUnresolvedFormula) return false;
                if (value.IsError) { _formulaReferenceError = value; return true; }
                if (value.Number is not double number || !value.IsBoolean && !value.IsNumericAggregateValue) continue;
                hasLogical = true;
                if (number != 0 != useAnd) result = !useAnd;
            }
            return true;
        }

        private bool TryEvaluateNot(string args, out bool result) {
            result = false;
            var tokens = SplitFormulaArguments(args);
            if (tokens.Count != 1 || !TryEvaluateCondition(tokens[0], out bool condition, out FormulaArgumentValue error)) {
                return false;
            }
            if (error.IsError) { _formulaReferenceError = error; return true; }

            result = !condition;
            return true;
        }

        private bool TryEvaluateCountBlank(string args, out double result) {
            result = 0;
            var tokens = SplitFormulaArguments(args);
            if (tokens.Count != 1 || !TryResolveFormulaRange(tokens[0], out var values)
                || ContainsUnresolvedFormula(values)) {
                return false;
            }

            FormulaRangeWalk walk = WalkRange(values);
            for (int index = 0; index < walk.Count; index++)
                if (IsFormulaBlankValue(values[index])) result += walk.Weight(index);
            return true;
        }

        private bool TryEvaluateSubtotal(string args, out double result) {
            result = 0;
            var tokens = SplitFormulaArguments(args);
            if (tokens.Count < 2 || !TryGetWholeNumberArgument(tokens[0], out int functionCode)) {
                return false;
            }

            bool ignoreHidden = functionCode > 100;
            functionCode %= 100;
            if (functionCode != 1 && functionCode != 2 && functionCode != 3 && functionCode != 4 && functionCode != 5 && functionCode != 9) {
                return false;
            }

            var values = new List<FormulaArgumentValue>();
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            for (int index = 1; index < tokens.Count; index++) {
                if (!TryResolveFormulaRange(tokens[index], out var rangeValues, ref remainingCellBudget)) {
                    return false;
                }

                IReadOnlyList<FormulaArgumentValue> stored = GetAggregateValues(rangeValues);
                if (!TryResolveFormulaRangeReferenceWithError(tokens[index], out ExcelSheet sheet, out int top, out int left, out _, out int right, out _)) {
                    values.AddRange(stored);
                    continue;
                }
                int columns = right - left + 1;
                for (int cell = 0; cell < stored.Count; cell++) {
                    // Subtotals inside the range are already part of the values they add up.
                    if (stored[cell].HasValue && IsNestedAggregate(sheet, top + cell / columns, left + cell % columns)
                        || ignoreHidden && sheet.TryGetRowElement(top + cell / columns, left)?.Hidden == true) continue;
                    values.Add(stored[cell]);
                }
            }
            if (values.Any(value => value.IsUnresolvedFormula)) return false;
            if (_formulaReferenceError.IsError) return true;

            // Hidden rows and nested subtotals can leave nothing, which counts and adds up to zero.
            if (functionCode == 3) {
                result = values.Count(value => !value.IsUnresolvedFormula && !IsFormulaBlankValue(value));
                return true;
            }

            var numbers = values.Where(value => value.IsNumericAggregateValue).Select(value => value.Number!.Value).ToList();
            if (functionCode == 2) {
                result = numbers.Count;
                return true;
            }

            if (functionCode == 9) {
                result = numbers.Sum();
                return true;
            }

            if (numbers.Count == 0) {
                return false;
            }

            if (functionCode == 1) {
                result = numbers.Average();
            } else if (functionCode == 4) {
                result = numbers.Max();
            } else {
                result = numbers.Min();
            }

            return true;
        }

        private bool TryEvaluateConditionalAggregate(string function, string args, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            var tokens = SplitFormulaArguments(args);
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            if (tokens.Count < 2 || tokens.Count > 3
                || !TryResolveFormulaRange(tokens[0], out var criteriaValues, ref remainingCellBudget)
                || !TryParseCriteria(tokens[1], out var criteria)) {
                return false;
            }

            var aggregateValues = criteriaValues;
            if (tokens.Count == 3) {
                // The values to add start at the third argument's first cell and take the shape of the tested range.
                if (TryResolveFormulaRangeReferenceWithError(tokens[0], out _, out int testedTop, out int testedLeft, out int testedBottom, out int testedRight, out _)
                    && TryResolveFormulaRangeReferenceWithError(tokens[2], out ExcelSheet sheet, out int top, out int left, out int bottom, out int right, out _)
                    && (bottom - top != testedBottom - testedTop || right - left != testedRight - testedLeft)) {
                    bottom = top + testedBottom - testedTop;
                    right = left + testedRight - testedLeft;
                    if (bottom > ExcelA1.MaxRows || right > ExcelA1.MaxColumns
                        || !TryReadFormulaRangeValues(sheet, top, left, bottom, right, out aggregateValues, ref remainingCellBudget)) return false;
                } else if (!TryResolveFormulaRange(tokens[2], out aggregateValues, ref remainingCellBudget)) {
                    return false;
                }
            } else if (function == "AVERAGEIF") {
                aggregateValues = criteriaValues;
            }
            if (ContainsUnresolvedFormula(criteriaValues) || ContainsUnresolvedFormula(aggregateValues)) return false;
            if (_formulaReferenceError.IsError) return true;
            if (aggregateValues.Count != criteriaValues.Count) return false;

            var walk = new FormulaRangeWalk(criteriaValues.Count);
            walk.Include(criteriaValues);
            walk.Include(aggregateValues);
            FormulaCandidateRows rows = FindCandidateRows(new[] { (criteriaValues, criteria) }, walk.Count);
            if (function == "COUNTIF") {
                while (rows.MoveNext())
                    if (MatchesCriteria(criteriaValues[rows.Current], criteria)) result += walk.Weight(rows.Current);
                return true;
            }

            double sum = 0;
            long numbers = 0;
            while (rows.MoveNext()) {
                int index = rows.Current;
                if (!MatchesCriteria(criteriaValues[index], criteria)) continue;
                FormulaArgumentValue value = aggregateValues[index];
                // Selected errors survive aggregation; unmatched errors remain irrelevant.
                if (value.IsError) {
                    error = value;
                    return false;
                }
                if (!value.IsNumericAggregateValue) continue;
                // An array value can repeat its last stored row to the end of the range.
                sum += value.Number!.Value * walk.Weight(index);
                numbers += walk.Weight(index);
            }

            if (function == "SUMIF") {
                result = sum;
                return true;
            }

            if (numbers == 0) {
                error = FormulaArgumentValue.Error("#DIV/0!");
                return false;
            }

            result = sum / numbers;
            return true;
        }
    }
}
