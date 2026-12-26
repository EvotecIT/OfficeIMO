using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateLookupFunction(string function, string args, out double result) {
            result = 0;
            if (!TryEvaluateLookupValue(function, args, out FormulaArgumentValue value) || !value.Number.HasValue) {
                return false;
            }

            result = value.Number.Value;
            return true;
        }

        private bool TryEvaluateLookupValue(string function, string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args, preserveEmpty: true);
            if (function == "XLOOKUP") {
                return TryEvaluateXLookupValue(tokens, out result);
            }

            if (tokens.Count < 3 || tokens.Count > 4
                || !TryResolveLookupArgument(tokens[0], out var lookupValue)
                || lookupValue.IsUnresolvedFormula
                || !TryResolveFormulaArgument(tokens[2], out FormulaArgumentValue indexValue)
                || !TryGetLookupPosition(indexValue, out int resultIndex, out FormulaArgumentValue indexError)) {
                return false;
            }
            FormulaArgumentValue modeValue = FormulaArgumentValue.Boolean(tokens.Count != 4 || tokens[3].Length > 0);
            if (tokens.Count == 4 && tokens[3].Length > 0
                && !TryResolveFormulaValueArgument(tokens[3], out modeValue)) return false;
            if (!modeValue.IsError && !modeValue.Number.HasValue) {
                // Text is no logical value, not even a cell with the text TRUE. A literal "TRUE" stays uncalculated.
                if (modeValue.Text is not string mode || mode.Any(char.IsDigit)
                    || modeValue.SourceCellKind != ExcelCellDataKind.Text && bool.TryParse(mode, out _)) return false;
                modeValue = FormulaArgumentValue.Error("#VALUE!");
            }
            int budget = MaxResolvedFormulaRangeCells;
            if (!TryResolveLookupSource(tokens[1], ref budget, out FormulaLookupSource source)) return false;
            if (_formulaReferenceError.IsError) return true;
            if (lookupValue.IsError) { result = lookupValue; return true; }
            if (modeValue.IsError) { result = modeValue; return true; }
            if (indexError.IsError) {
                // An error as the column or row number counts as one the table lacks, while text is no number.
                result = indexValue.IsError ? FormulaArgumentValue.Error("#REF!") : indexError;
                return true;
            }
            if (source.Error.IsError) { result = source.Error; return true; }
            lookupValue = NormalizeLookupResult(lookupValue);
            bool vertical = function == "VLOOKUP", approximate = modeValue.Number != 0d;
            if (resultIndex < 1 || resultIndex > (vertical ? source.Columns : source.Rows)) {
                result = FormulaArgumentValue.Error(resultIndex < 1 ? "#VALUE!" : "#REF!");
                return true;
            }
            int matchMode = approximate ? -1 : !lookupValue.Number.HasValue ? 2 : 0;
            FormulaLookupSource vector = (vertical ? source.Column(0) : source.Row(0)).WithPlainValues();
            if (!TryFindLookupPosition(lookupValue, vector, matchMode, 1, out int position,
                out FormulaArgumentValue failure, sortedApproximate: approximate)) {
                if (failure.IsUnresolvedFormula) return false;
                result = failure.IsError ? failure : FormulaArgumentValue.Error("#N/A");
                return true;
            }
            result = (vertical ? source.At(position - 1, resultIndex - 1) : source.At(resultIndex - 1, position - 1)).AsScalarValue();
            return !result.IsUnresolvedFormula;
        }

        private bool TryEvaluateXLookupValue(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (!TrySelectXLookupSource(tokens, out FormulaLookupSource selected) || selected.Count != 1) return false;
            // Preserve a selected empty reference until its consumer chooses value semantics.
            result = selected[0];
            return !result.IsUnresolvedFormula;
        }

        private bool TrySelectXLookupSource(IReadOnlyList<string> tokens, out FormulaLookupSource selected,
            FormulaArgumentValue? suppliedLookup = null, FormulaLookupSource? lookupSource = null, FormulaLookupSource? returnSource = null) {
            selected = null!;
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            FormulaArgumentValue lookupValue = suppliedLookup.GetValueOrDefault();
            FormulaLookupSource lookupValues = lookupSource!, returnValues = returnSource!;
            if (tokens.Count < 3 || tokens.Count > 6
                || (!suppliedLookup.HasValue && !TryResolveLookupArgument(tokens[0], out lookupValue))
                || lookupSource == null && !TryResolveLookupSource(tokens[1], ref remainingCellBudget, out lookupValues)
                || returnSource == null && !TryResolveLookupSource(tokens[2], ref remainingCellBudget, out returnValues)) {
                return false;
            }

            int matchMode = 0, searchMode = 1;
            FormulaArgumentValue matchError = default, modeError = default;
            if ((tokens.Count >= 5 && tokens[4].Length > 0
                    && !TryGetModernLookupMode(tokens[4], search: false, out matchMode, out matchError))
                || (tokens.Count >= 6 && tokens[5].Length > 0
                    && !TryGetModernLookupMode(tokens[5], search: true, out searchMode, out modeError))) return false;

            if (lookupValue.IsUnresolvedFormula) return false;
            FormulaArgumentValue error = _formulaReferenceError.IsError ? _formulaReferenceError
                : lookupValue.IsError ? lookupValue : matchError.IsError ? matchError : modeError.IsError ? modeError
                : lookupValues.Error.IsError ? lookupValues.Error : returnValues.Error;
            bool vertical = lookupValues.Columns == 1 && (lookupValues.Rows > 1 || returnValues.Rows == 1);
            if (!error.IsError && ((lookupValues.Rows != 1 && lookupValues.Columns != 1)
                || (vertical ? lookupValues.Rows != returnValues.Rows : lookupValues.Columns != returnValues.Columns)))
                error = FormulaArgumentValue.Error("#VALUE!");
            if (error.IsError) { selected = LookupScalarSource(error); return true; }
            if (TryFindLookupPosition(lookupValue, lookupValues.WithPlainValues(), matchMode, searchMode, out int position, out FormulaArgumentValue searchFailure)) {
                selected = vertical ? returnValues.Row(position - 1) : returnValues.Column(position - 1);
                return true;
            }

            if (searchFailure.IsUnresolvedFormula) return false;
            if (searchFailure.IsError) { selected = LookupScalarSource(searchFailure); return true; }
            if (tokens.Count >= 4 && tokens[3].Length > 0) {
                if (!TryResolveFormulaArgument(tokens[3], out FormulaArgumentValue fallback) || fallback.IsUnresolvedFormula) return false;
                selected = LookupScalarSource(fallback);
                return true;
            }

            selected = LookupScalarSource(FormulaArgumentValue.Error("#N/A"));
            return true;
        }

        /// <summary>
        /// Resolves an integral lookup operand without discarding a typed Excel error.
        /// Unsupported or unresolved operands still leave the owning formula unevaluated.
        /// </summary>
        private bool TryGetLookupIntegerArgument(string token, out int number, out FormulaArgumentValue error) {
            number = 0;
            error = default;
            if (!TryResolveFormulaValueArgument(token, out FormulaArgumentValue value)) return false;
            if (value.IsError) { error = value; return true; }
            // A position is cut to its whole part.
            return value.Number.HasValue && TryGetWholeNumber(Math.Truncate(value.Number.Value), out number);
        }

        private bool TryGetModernLookupMode(string token, bool search, out int mode, out FormulaArgumentValue error) {
            mode = 0;
            if (!TryFinancialScalar(token, out double numeric, out error)) return false;
            if (error.IsError) return true;

            // Unlike INDEX position operands, these arguments round down toward negative infinity.
            double integer = Math.Floor(numeric);
            if (integer > (search ? 2 : 3) || (search ? integer < -2 || integer == 0 : integer < -1)) {
                error = FormulaArgumentValue.Error("#VALUE!");
            } else {
                mode = (int)integer;
            }
            return true;
        }

        private bool TryResolveLookupArgument(string token, out FormulaArgumentValue value) {
            if (string.IsNullOrWhiteSpace(token)) { value = default; return true; }
            return TryResolveFormulaArgument(token, out value);
        }

        // Row/column positions coerce numeric text and truncate fractions. Modes
        // retain their separate discrete-value qualification above.
        private bool TryGetLookupPositionArgument(string token, out int number, out FormulaArgumentValue error,
            bool requireInteger = false, bool truncateNegativeFractions = false) {
            number = 0;
            error = default;
            FormulaArgumentValue value;
            // An ordinary formula reads one position, the first of a constant.
            if (t_formulaArrayMode == FormulaArrayMode.Ordinary && token.Length > 0 && token[0] == '{') {
                if (!TryReadFirstConstantElement(token, out value)) return false;
            } else if (!TryResolveFormulaArgument(token, out value)) return false;
            return TryGetLookupPosition(value, out number, out error, requireInteger, truncateNegativeFractions);
        }

        private static bool TryGetLookupPosition(FormulaArgumentValue value, out int number, out FormulaArgumentValue error,
            bool requireInteger = false, bool truncateNegativeFractions = false) {
            number = 0;
            error = default;
            if (value.IsUnresolvedFormula) return false;
            if (value.IsError) { error = value; return true; }
            double position = value.Number ?? 0d;
            if (value.HasValue && !value.Number.HasValue
                && !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out position)) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (!IsFinite(position) || (requireInteger && position != Math.Truncate(position))) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            number = position < 0 ? (truncateNegativeFractions && position > -1 ? 0 : -1)
                : position >= int.MaxValue ? int.MaxValue : (int)Math.Truncate(position);
            return true;
        }

        // Scalar value contexts and published cell caches coerce an empty reference
        // to zero. Reference-sensitive consumers retain the raw blank instead.
        private static FormulaArgumentValue NormalizeLookupResult(FormulaArgumentValue value) =>
            !value.HasValue && !value.IsUnresolvedFormula
                ? new FormulaArgumentValue(0d, "0", isUnevaluatedFormulaCache: value.IsUnevaluatedFormulaCache) : value;

        private bool TryEvaluateSumProduct(string args, out double result) {
            result = 0;
            if (!TryEvaluateSumProductValue(args, out FormulaArgumentValue value) || !value.Number.HasValue) return false;
            result = value.Number.Value;
            return true;
        }

        private bool TryEvaluateSumProductValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args);
            if (tokens.Count == 0) {
                return false;
            }

            var factors = new List<FormulaLookupSource>();
            long storedCells = 0;
            FormulaArgumentValue firstError = default;
            int rows = -1, columns = -1;
            bool mismatchedShape = false;
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            foreach (string token in tokens) {
                if (!TryResolveLookupSource(token, ref remainingCellBudget, out FormulaLookupSource source,
                    preserveScalarValue: true)) return false;
                if (rows < 0) { rows = source.Rows; columns = source.Columns; }
                else if (rows != source.Rows || columns != source.Columns) mismatchedShape = true;
                source = source.WithPlainValues();
                int stored = source.StoredRows * source.Columns;
                if ((storedCells += stored) > MaxResolvedFormulaRangeCells) return false;
                for (int index = 0; index < stored; index++) {
                    FormulaArgumentValue value = source[index];
                    if (value.IsUnresolvedFormula) return false;
                    if (value.IsError) { if (!firstError.IsError) firstError = value; }
                    else if (!value.HasValue || value.IsBoolean || !value.IsNumericAggregateValue) {
                        if (value.IsUnevaluatedFormulaCache) return false;
                        // Array blanks and nonnumeric elements contribute zero;
                        // Excel rejects a single blank argument with #VALUE!.
                        if (!value.HasValue && source.Count == 1 && !firstError.IsError)
                            firstError = FormulaArgumentValue.Error("#VALUE!");
                    } else if (!IsFinite(value.Number!.Value)) return false;
                }
                factors.Add(source);
            }
            if (_formulaReferenceError.IsError) return true;
            if (firstError.IsError) { result = firstError; return true; }
            if (mismatchedShape) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }

            double sum = 0;
            int storedRows = factors.Max(source => source.StoredRows);
            for (int index = 0; index < storedRows * columns; index++) {
                double product = 1d;
                foreach (FormulaLookupSource source in factors) {
                    FormulaArgumentValue value = source[index];
                    product *= value.IsBoolean || !value.IsNumericAggregateValue ? 0d : value.Number!.Value;
                }

                // Rows after the last stored one repeat it.
                if (index >= (storedRows - 1) * columns) product *= rows - storedRows + 1;
                sum += product;
            }
            result = IsFinite(sum) ? new FormulaArgumentValue(sum, InvariantNumberText.Get(sum)) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

    }
}
