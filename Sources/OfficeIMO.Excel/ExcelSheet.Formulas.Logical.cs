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

            if (!TrySelectIfsBranch(tokens, out int selected, out result)) return false;
            return result.IsError || TryResolveFormulaBranchArgument(tokens[selected], out result);
        }

        private bool TrySelectIfsBranch(IReadOnlyList<string> tokens, out int selected, out FormulaArgumentValue error) {
            error = default;
            for (selected = 1; selected < tokens.Count; selected += 2) {
                if (!TryEvaluateCondition(tokens[selected - 1], out bool condition, out error)) return false;
                if (error.IsError || condition) return true;
            }
            error = FormulaArgumentValue.Error("#N/A");
            return true;
        }

        private bool TryEvaluateSwitchValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count < 3) {
                return false;
            }

            if (!TrySelectSwitchBranch(tokens, out int selected, out result)) return false;
            return result.IsError || TryResolveFormulaBranchArgument(tokens[selected], out result);
        }

        private bool TrySelectSwitchBranch(IReadOnlyList<string> tokens, out int selected, out FormulaArgumentValue error) {
            selected = 0;
            error = default;
            if (!TryResolveFormulaValueArgument(tokens[0], out FormulaArgumentValue expression)) {
                return false;
            }

            int pairEnd = tokens.Count;
            if (expression.IsError) { error = expression; return true; }
            bool hasDefault = tokens.Count % 2 == 0;
            if (hasDefault) {
                pairEnd--;
            }

            for (int index = 1; index < pairEnd; index += 2) {
                if (!TryResolveFormulaValueArgument(tokens[index], out FormulaArgumentValue candidate)) {
                    return false;
                }

                if (candidate.IsError) { error = candidate; return true; }
                if (!FormulaValuesEqual(expression, candidate)) {
                    continue;
                }

                selected = index + 1;
                return true;
            }

            if (hasDefault) selected = tokens.Count - 1;
            else error = FormulaArgumentValue.Error("#N/A");
            return true;
        }

        private bool TryEvaluateChooseValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (tokens.Count < 2 || !TryGetLookupIntegerArgument(tokens[0], out int index, out FormulaArgumentValue error)) {
                return false;
            }
            if (error.IsError) { result = error; return true; }

            if (index < 1 || index >= tokens.Count) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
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
                // One value of a reference to several cells is that of its first cell.
                if (!TryResolveFormulaReferenceArgument(tokens[0], out _, out int row, out int column)
                    && (t_formulaArrayMode != FormulaArrayMode.Ordinary || !TryResolveFormulaRangeReference(tokens[0], out _, out row, out column, out _, out _))) {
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
                if (LosesArray(literal, constantsKeepRanges: false)) return false;
                if (TryResolveFormulaArgument(literal, out FormulaArgumentValue scalar) && scalar.HasValue
                    && !scalar.IsUnresolvedFormula && !scalar.IsUnevaluatedFormulaCache) {
                    if (scalar.IsError) _formulaReferenceError = scalar;
                    else result = 1;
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

        /// <summary>The formula of a cell as Excel shows it, or <c>#N/A</c> for a cell without one.</summary>
        private bool TryEvaluateFormulaText(string token, out FormulaArgumentValue result) {
            result = default;
            if (!TryResolveFormulaRangeReference(token, out ExcelSheet sheet, out int row, out int column, out _, out _)) return _formulaReferenceError.IsError;
            ExcelFormulaCell cell = sheet.GetFormulaCell(row, column);
            string formula = !cell.HasFormula ? string.Empty : sheet.ResolveCellFormulaText(cell,
                cell.FormulaKind == ExcelFormulaKind.Shared && string.IsNullOrEmpty(cell.FormulaText) ? GetFormulaEvaluationSharedDefinitions(sheet) : null);
            if (formula.Length == 0) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            formula = formula.TrimStart('=');
            string display = ExcelFormulaStorage.ToDisplayText(_excelDocument.ShowExternalWorkbookReferences(formula));
            // A spill range that is a whole ordinary formula shows one of its values.
            string intersection = cell.FormulaKind != ExcelFormulaKind.Array && TryGetSpillAnchorOperand(formula, out _) ? "=@" : "=";
            result = new FormulaArgumentValue(null, intersection + display);
            return true;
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
            if (tokens.Count != 1 || !TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            FormulaArgumentValue condition = CoerceIfCondition(value);
            if (condition.IsError) { _formulaReferenceError = condition; return true; }

            result = condition.Number!.Value == 0;
            return true;
        }

        private bool TryEvaluateCountBlank(string args, out double result) {
            result = 0;
            var tokens = SplitFormulaArguments(args);
            if (tokens.Count != 1) return false;
            string range = tokens[0];
            if (RefersToLinkedCells(ref range) || !TryResolveFormulaRange(range, out var values)
                || ContainsUnresolvedFormula(values)) {
                return false;
            }

            FormulaRangeWalk walk = WalkRange(values);
            for (int index = 0; index < walk.Count; index++)
                if (IsFormulaBlankValue(values[index])) result += walk.Weight(index);
            return true;
        }

        private bool IsEvaluatedCellWithin(ExcelSheet sheet, int top, int left, int bottom, int right) =>
            sheet.FormulaSheetKey == FormulaSheetKey && _formulaEvaluationCellReference != null
                && TryParseCellReference(_formulaEvaluationCellReference, out int row, out int column)
                && row >= top && row <= bottom && column >= left && column <= right;

        /// <summary>
        /// Reads the cells SUMIF adds when its own cell lies in the range to add, as in a summary below the data that
        /// totals whole columns. SUMIF depends only on the cells it selects, so the others stay blank here.
        /// </summary>
        private bool TryReadMatchingCells(ExcelSheet sheet, int top, int left, int bottom, int right,
            IReadOnlyList<FormulaArgumentValue> criteriaValues, in FormulaCriteria criteria, out IReadOnlyList<FormulaArgumentValue> values, ref int budget) {
            values = Array.Empty<FormulaArgumentValue>();
            int rows = bottom - top + 1, columns = right - left + 1;
            bottom = GetStoredRangeBottom(sheet, top, left, bottom, right);
            if (ContainsUnresolvedFormula(criteriaValues) || criteriaValues.Count != (long)rows * columns
                || !TryGetFormulaRangeCellCount(top, left, bottom, right, out int cellCount) || cellCount > budget) return false;
            budget -= cellCount;
            var cells = new FormulaArgumentValue[cellCount];
            for (int index = 0; index < cells.Length; index++)
                if (MatchesCriteria(criteriaValues[index], criteria)) cells[index] = ResolveFormulaDependency(sheet, top + index / columns, left + index % columns);
            values = CreateRangeValues(cells, rows, columns);
            return true;
        }

        private bool TryEvaluateConditionalAggregate(string function, string args, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            var tokens = SplitFormulaArguments(args);
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            if (tokens.Count < 2 || tokens.Count > 3
                || !TryResolveCriteriaRange(tokens[0], out var criteriaValues, ref remainingCellBudget)
                || !TryParseCriteria(tokens[1], out var criteria)) {
                return false;
            }

            var aggregateValues = criteriaValues;
            if (tokens.Count == 3) {
                // The values to add start at the third argument's first cell and take the shape of the tested range.
                ExcelSheet sheet = this;
                int top = 0, left = 0, bottom = 0, right = 0;
                bool references = TryResolveFormulaRangeReferenceWithError(tokens[0], out _, out int testedTop, out int testedLeft, out int testedBottom, out int testedRight, out _)
                    && TryResolveFormulaRangeReferenceWithError(tokens[2], out sheet, out top, out left, out bottom, out right, out _);
                bool sameShape = !references || bottom - top == testedBottom - testedTop && right - left == testedRight - testedLeft;
                if (references) {
                    if (sheet._linkedSheet != null) return false;
                    bottom = top + testedBottom - testedTop;
                    right = left + testedRight - testedLeft;
                    if (bottom > ExcelA1.MaxRows || right > ExcelA1.MaxColumns) return false;
                }
                if (references && function == "SUMIF" && IsEvaluatedCellWithin(sheet, top, left, bottom, right)) {
                    if (!TryReadMatchingCells(sheet, top, left, bottom, right, criteriaValues, criteria, out aggregateValues, ref remainingCellBudget)) return false;
                } else if (!sameShape) {
                    if (!TryReadFormulaRangeValues(sheet, top, left, bottom, right, out aggregateValues, ref remainingCellBudget)) return false;
                } else if (!TryResolveCriteriaRange(tokens[2], out aggregateValues, ref remainingCellBudget)) {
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
