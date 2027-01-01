using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryResolveFormulaArgumentNumbers(string token, out List<double> numbers) {
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            return TryResolveFormulaArgumentNumbers(token, out numbers, ref remainingCellBudget);
        }

        private bool TryResolveFormulaArgumentNumbers(string token, out List<double> numbers, ref int remainingCellBudget) {
            numbers = new List<double>();
            if (TryResolveFormulaRange(token, out var values, ref remainingCellBudget, out bool isReference)) {
                foreach (var value in values) {
                    // Keep positional series numeric-only; dropping entries here would misalign paired ranges.
                    if (!value.IsNumericAggregateValue || !IsFinite(value.Number!.Value)) {
                        return false;
                    }

                    numbers.Add(value.Number!.Value);
                }

                return true;
            }
            if (isReference) return false;

            if (!TryEvaluateFormulaOrNumeric(token, out double numeric) || !IsFinite(numeric)) {
                return false;
            }

            numbers.Add(numeric);
            return true;
        }

        private bool TryEvaluateMultiCriteriaAggregate(string function, string args, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            var tokens = SplitFormulaArguments(args);
            bool countOnly = function == "COUNTIFS";
            if (countOnly) {
                if (tokens.Count < 2 || tokens.Count % 2 != 0) {
                    return false;
                }
            } else if (tokens.Count < 3 || tokens.Count % 2 != 1) {
                return false;
            }

            int criteriaStart = countOnly ? 0 : 1;
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            IReadOnlyList<FormulaArgumentValue>? aggregateValues = null;
            if (!countOnly && !TryResolveCriteriaRange(tokens[0], out aggregateValues, ref remainingCellBudget)) {
                return false;
            }

            var criteriaSets = new List<(IReadOnlyList<FormulaArgumentValue> Values, FormulaCriteria Criteria)>();
            int expectedCount = aggregateValues?.Count ?? -1;
            bool differentSizes = false;
            for (int index = criteriaStart; index < tokens.Count; index += 2) {
                if (!TryResolveCriteriaRange(tokens[index], out var criteriaValues, ref remainingCellBudget)
                    || !TryParseCriteria(tokens[index + 1], out var criteria)) {
                    return false;
                }

                if (expectedCount < 0) {
                    expectedCount = criteriaValues.Count;
                } else if (criteriaValues.Count != expectedCount) {
                    differentSizes = true;
                }

                criteriaSets.Add((criteriaValues, criteria));
            }
            if ((aggregateValues != null && ContainsUnresolvedFormula(aggregateValues))
                || criteriaSets.Any(set => ContainsUnresolvedFormula(set.Values))) return false;
            if (_formulaReferenceError.IsError) return true;
            if (differentSizes) return FailFormula("#VALUE!");

            var sets = criteriaSets.ToArray();
            var walk = new FormulaRangeWalk(expectedCount);
            if (aggregateValues != null) walk.Include(aggregateValues);
            foreach (var set in sets) walk.Include(set.Values);
            if (countOnly || function is "SUMIFS" or "AVERAGEIFS") {
                // Count and sum in row order, as the list-based path below adds them, without collecting matches.
                int count = 0, numeric = 0;
                double sum = 0;
                FormulaArgumentValue firstError = default;
                FormulaCandidateRows rows = FindCandidateRows(sets, walk.Count);
                while (rows.MoveNext()) {
                    int rowIndex = rows.Current;
                    if (!MatchesAllCriteria(sets, rowIndex)) continue;
                    count += walk.Weight(rowIndex);
                    if (countOnly) continue;
                    FormulaArgumentValue selected = aggregateValues![rowIndex];
                    if (selected.IsError) {
                        if (!firstError.IsError) firstError = selected;
                    } else if (selected.IsNumericAggregateValue) {
                        sum += selected.Number!.Value * walk.Weight(rowIndex);
                        numeric += walk.Weight(rowIndex);
                    }
                }
                if (countOnly) {
                    result = count;
                    return true;
                }
                // Qualify every input before publishing a selected operand error.
                // Numeric filtering must not turn an error into an empty or partial aggregate.
                error = firstError;
                if (function == "AVERAGEIFS" && !error.IsError && numeric == 0) error = FormulaArgumentValue.Error("#DIV/0!");
                if (error.IsError) return false;
                result = function == "AVERAGEIFS" ? sum / numeric : sum;
                return true;
            }

            var matched = new List<FormulaArgumentValue>();
            // The rows after the last stored one are equal, so one of them stands for all in a minimum or maximum.
            FormulaCandidateRows candidates = FindCandidateRows(sets, walk.Count);
            while (candidates.MoveNext()) {
                if (MatchesAllCriteria(sets, candidates.Current)) matched.Add(aggregateValues![candidates.Current]);
            }

            error = matched.FirstOrDefault(value => value.IsError);
            if (error.IsError) return false;

            var numbers = matched.Where(value => value.IsNumericAggregateValue).Select(value => value.Number!.Value).ToList();

            if (numbers.Count == 0) return true;
            result = function == "MINIFS" ? numbers.Min() : numbers.Max();
            return true;
        }

        /// <summary>Resolves a range argument; a deleted reference left in its place makes the whole result that error.</summary>
        private bool TryResolveCriteriaRange(string token, out IReadOnlyList<FormulaArgumentValue> values, ref int remainingCellBudget) {
            if (!TryParseFormulaErrorLiteral(token, out string errorCode)) return TryResolveOwnCells(token, out values, ref remainingCellBudget);
            values = Array.Empty<FormulaArgumentValue>();
            if (!_formulaReferenceError.IsError) _formulaReferenceError = FormulaArgumentValue.Error(errorCode);
            return true;
        }

        /// <summary>Resolves a range that has to be in this workbook, in whatever form it is written; see <see cref="NeedsOpenWorkbook"/>.</summary>
        private bool TryResolveOwnCells(string token, out IReadOnlyList<FormulaArgumentValue> values, ref int remainingCellBudget) {
            values = Array.Empty<FormulaArgumentValue>();
            if (RefersToLinkedCells(ref token)) return false;
            int linkedReads = LinkedReads;
            return TryResolveFormulaRange(token, out values, ref remainingCellBudget) && LinkedReads == linkedReads;
        }

        private int LinkedReads => _formulaEvaluationDepthFrames is { Count: > 0 } frames ? frames.Peek().LinkedReads : 0;

        private void NoteLinkedRead(ExcelSheet sheet) {
            if (sheet._linkedSheet != null) NoteLinkedRead();
        }

        private void NoteLinkedRead() {
            if (_formulaEvaluationDepthFrames is { Count: > 0 } frames) frames.Peek().LinkedReads++;
        }

        /// <summary>
        /// Whether a function that takes the cells themselves, not their values, gets cells of another workbook. Excel calculates
        /// these only while that workbook is open, so the saved result stays. The criteria and database functions, COUNTBLANK,
        /// SUBTOTAL, AGGREGATE, OFFSET and INDIRECT check the ranges they resolve themselves.
        /// </summary>
        private bool NeedsOpenWorkbook(string function, string arguments) {
            if (function is not ("RANK" or "RANK.EQ" or "RANK.AVG" or "FORMULATEXT" or "ISFORMULA" or "ISREF" or "SHEET" or "SHEETS" or "AREAS"
                or "GETPIVOTDATA") || _excelDocument.LinkedWorkbooks.IsEmpty) return false;
            // RANK takes its number and order as values.
            IEnumerable<string> cells = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (function.StartsWith("RANK", StringComparison.Ordinal)) cells = cells.Skip(1).Take(1);
            foreach (string argument in cells) {
                string token = StripReferenceParentheses(argument);
                if (MayBeRange(token) && RefersToLinkedCells(ref token)) return true;
            }
            return false;
        }

        /// <summary>
        /// Whether a range argument reads another workbook, also through a name. Excel tests criteria against cells of an open
        /// workbook only, never against the values stored with a link, so the saved result stays. An IF is replaced by the
        /// argument it hands on, so that a random condition is calculated once.
        /// </summary>
        private bool RefersToLinkedCells(ref string token) {
            if (_excelDocument.LinkedWorkbooks.IsEmpty) return false;
            while (t_formulaArrayMode == FormulaArrayMode.Ordinary && TrySelectRangeBranch(token, out string branch)) token = branch;
            return TryResolveFormulaRangeReferenceWithError(token, out ExcelSheet sheet, out _, out _, out _, out _, out _) && sheet._linkedSheet != null;
        }

        private static bool MatchesAllCriteria((IReadOnlyList<FormulaArgumentValue> Values, FormulaCriteria Criteria)[] sets, int rowIndex) {
            for (int index = 0; index < sets.Length; index++) {
                if (!MatchesCriteria(sets[index].Values[rowIndex], sets[index].Criteria)) return false;
            }
            return true;
        }

        private bool ContainsUnresolvedFormula(IReadOnlyList<FormulaArgumentValue> values) {
            values = GetStoredValues(values);
            if (TryGetValueIndex(values, out _)) return false;
            for (int index = 0; index < values.Count; index++) {
                if (values[index].IsUnresolvedFormula) return true;
            }
            return false;
        }

        private bool TryEvaluateCondition(string condition, out bool result) {
            return TryEvaluateCondition(condition, out result, out FormulaArgumentValue error) && !error.IsError;
        }

        private bool TryEvaluateCondition(string condition, out bool result, out FormulaArgumentValue error) {
            result = false;
            error = default;
            if (!TryResolveFormulaArgument(condition, out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            if (value.IsError) { error = value; return true; }
            if (!value.HasValue && value.SourceCellKind == ExcelCellDataKind.Blank) return true;
            if (!value.Number.HasValue) return false;
            result = Math.Abs(value.Number.Value) >= double.Epsilon;
            return true;
        }

        private static bool TryCompareFormulaValues(FormulaArgumentValue left, string comparisonOperator, FormulaArgumentValue right, out bool result) {
            result = false;
            // A blank reference compares as zero, FALSE or empty text, whichever the other operand is.
            // An actual empty text value retains text comparison semantics.
            if (!left.HasValue && right.Number.HasValue) left = FormulaArgumentValue.FromNumber(0d, right.IsBoolean);
            if (!right.HasValue && left.Number.HasValue) right = FormulaArgumentValue.FromNumber(0d, left.IsBoolean);
            int comparison;
            int leftKind = GetComparisonKind(left), rightKind = GetComparisonKind(right);
            if (leftKind != rightKind) {
                // Values of different types are never equal: numbers sort before text, and text before logical values.
                comparison = leftKind.CompareTo(rightKind);
            } else if (left.Number.HasValue && right.Number.HasValue) {
                comparison = CompareFormulaNumbers(left.Number.Value, right.Number.Value);
            } else {
                string leftText = left.Text ?? (left.Number.HasValue ? InvariantNumberText.Get(left.Number.Value) : string.Empty);
                string rightText = right.Text ?? (right.Number.HasValue ? InvariantNumberText.Get(right.Number.Value) : string.Empty);
                comparison = string.Compare(leftText, rightText, StringComparison.OrdinalIgnoreCase);
            }

            switch (comparisonOperator) {
                case ">":
                    result = comparison > 0;
                    return true;
                case "<":
                    result = comparison < 0;
                    return true;
                case ">=":
                    result = comparison >= 0;
                    return true;
                case "<=":
                    result = comparison <= 0;
                    return true;
                case "=":
                    result = comparison == 0;
                    return true;
                case "<>":
                    result = comparison != 0;
                    return true;
                default:
                    return false;
            }
        }

        private static int GetComparisonKind(FormulaArgumentValue value) =>
            value.IsBoolean ? 2 : value.Number.HasValue ? 0 : 1;

        private bool TryParseCriteria(string token, out FormulaCriteria criteria) {
            string value = token.Trim();

            if (!TryResolveFormulaArgument(value, out FormulaArgumentValue criteriaValue)
                || criteriaValue.IsUnresolvedFormula) {
                criteria = default;
                return false;
            }
            if (criteriaValue.IsError) {
                criteria = new FormulaCriteria("=", string.Empty, null, criteriaValue.ErrorCode);
                return true;
            }
            value = FormulaValueToText(NormalizeLookupResult(criteriaValue));

            string op = string.Empty;
            foreach (string candidate in new[] { ">=", "<=", "<>", ">", "<", "=" }) {
                if (value.StartsWith(candidate, StringComparison.Ordinal)) {
                    op = candidate;
                    value = value.Substring(candidate.Length);
                    break;
                }
            }

            // A criterion reads its text as a cell entry does: "5%", "$1,000" and "1/31/2024" are numbers.
            string entry = value.Trim();
            double? number = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(entry, NumberStyles.Float, CultureInfo.InvariantCulture, out double numeric)
                || entry.Length > 1 && (TryParseValueFormattedNumber(entry, out numeric)
                    || TryParseValueCalendarText(entry, out numeric) || TryParseValueTimeText(entry, out numeric))
                ? numeric
                : (double?)null;

            criteria = new FormulaCriteria(op, value, number, logical: bool.TryParse(value, out bool logical) ? logical : null);
            return true;
        }

        private static bool MatchesCriteria(in FormulaArgumentValue value, in FormulaCriteria criteria) {
            if (criteria.ErrorCode != null) {
                return value.IsError && string.Equals(value.ErrorCode, criteria.ErrorCode, StringComparison.Ordinal);
            }
            // A bare "=" finds empty cells and a bare "<>" the others, among them cells that hold empty text.
            if (criteria.Kind == FormulaCriteriaOperator.Blank) return !value.HasValue;
            if (criteria.Kind == FormulaCriteriaOperator.NotBlank) return value.HasValue;
            // Error cells are distinct from ordinary text, including a literal "#N/A".
            // They satisfy an ordinary not-equal criterion, but no text/numeric ordering or wildcard.
            if (value.IsError) return criteria.Kind == FormulaCriteriaOperator.NotEqual;

            if (criteria.Logical is bool logical) {
                bool matches = value.IsBoolean && value.Number != 0 == logical;
                return criteria.Kind switch {
                    FormulaCriteriaOperator.NotEqual => !matches,
                    FormulaCriteriaOperator.Equal => matches,
                    FormulaCriteriaOperator.GreaterThan => value.IsBoolean && !logical && !matches,
                    FormulaCriteriaOperator.LessThan => value.IsBoolean && logical && !matches,
                    FormulaCriteriaOperator.GreaterThanOrEqual => value.IsBoolean && (!logical || matches),
                    _ => value.IsBoolean && (logical || matches)
                };
            }
            // Numbers and text are never equal to a logical value.
            if (value.IsBoolean) return criteria.Kind == FormulaCriteriaOperator.NotEqual;

            if (criteria.Number.HasValue && value.Number.HasValue) {
                double left = value.Number.Value;
                double right = criteria.Number.Value;
                switch (criteria.Kind) {
                    case FormulaCriteriaOperator.GreaterThan:
                        return left > right;
                    case FormulaCriteriaOperator.LessThan:
                        return left < right;
                    case FormulaCriteriaOperator.GreaterThanOrEqual:
                        return left >= right;
                    case FormulaCriteriaOperator.LessThanOrEqual:
                        return left <= right;
                    case FormulaCriteriaOperator.NotEqual:
                        return left != right;
                    default:
                        return left == right;
                }
            }

            // An ordering criterion only finds values of its own type, so empty cells never match one.
            if (criteria.Kind is not (FormulaCriteriaOperator.Equal or FormulaCriteriaOperator.NotEqual)) {
                if (criteria.Number.HasValue || value.Number.HasValue || !value.HasValue || criteria.Text.Length == 0) return false;
                int order = string.Compare(value.Text, criteria.Text, StringComparison.OrdinalIgnoreCase);
                return criteria.Kind switch {
                    FormulaCriteriaOperator.GreaterThan => order > 0,
                    FormulaCriteriaOperator.LessThan => order < 0,
                    FormulaCriteriaOperator.GreaterThanOrEqual => order >= 0,
                    _ => order <= 0
                };
            }
            // A pattern only matches text; an empty cell and a number are not text.
            bool equal = criteria.IsTextPattern && !criteria.Number.HasValue
                ? !value.Number.HasValue && value.HasValue && MatchesFormulaWildcard(criteria.Text, value.Text ?? string.Empty)
                : string.Equals(value.Text ?? string.Empty, criteria.Text, StringComparison.OrdinalIgnoreCase);
            return equal == (criteria.Kind == FormulaCriteriaOperator.Equal);
        }

        private static bool IsFormulaBlankValue(FormulaArgumentValue value) {
            return !value.IsUnresolvedFormula && !value.Number.HasValue && string.IsNullOrEmpty(value.Text);
        }

        private static bool TryGetSupportedDecimalPlaces(double value, out int digits) {
            digits = 0;
            if (!(value > -16 && value < 16)) return false;
            digits = (int)Math.Truncate(value);
            return true;
        }

        private static double RoundAtDigits(double value, int digits, MidpointRounding mode) {
            // Excel rounds decimal midpoints despite the binary representation of values
            // such as 1.255. Decimal conversion normalizes the input's 15 significant digits.
            if (Math.Abs(value) < (double)decimal.MaxValue) {
                try {
                    decimal number = OfficeDecimalConversion.FromDouble(value);
                    if (digits >= 0) return (double)decimal.Round(number, digits, mode);
                    decimal scale = OfficeDecimalConversion.FromDouble(Math.Pow(10, -digits));
                    return (double)(decimal.Round(number / scale, 0, mode) * scale);
                } catch (OverflowException) {
                    // Rounding can cross decimal's upper bound; doubles still represent it.
                }
            }
            if (digits >= 0) {
                // Past decimal's range a double has no fractional digits left, and Math.Round accepts at most 15.
                return digits > 15 ? value : OfficeRounding.Round(value, digits, mode);
            }

            double factor = Math.Pow(10, -digits);
            return Math.Round(value / factor, 0, mode) * factor;
        }

        private static double CalculateMedian(List<double> numbers) {
            var sorted = numbers.OrderBy(value => value).ToList();
            int middle = sorted.Count / 2;
            if (sorted.Count % 2 == 1) return sorted[middle];
            double left = sorted[middle - 1], right = sorted[middle];
            return left >= 0d || right <= 0d ? left + (right - left) / 2d : (left + right) / 2d;
        }

        private static int CompareFormulaNumbers(double left, double right) {
            // Comparison follows spreadsheet decimal precision without changing the
            // full-precision numbers stored in caches or passed to financial solvers.
            double normalizedLeft = NormalizeFormulaComparisonNumber(left);
            double normalizedRight = NormalizeFormulaComparisonNumber(right);
            return normalizedLeft.CompareTo(normalizedRight);
        }

        private static double NormalizeFormulaComparisonNumber(double value) {
            // A whole number below 10^15 has at most 15 significant digits, so the G15 round trip returns it unchanged.
            if (Math.Abs(value) < 1e15 && Math.Floor(value) == value) return value;
            double normalized;
#if NETCOREAPP
            Span<char> text = stackalloc char[32];
            if (value.TryFormat(text, out int written, "G15", CultureInfo.InvariantCulture))
                return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text.Slice(0, written), NumberStyles.Float, CultureInfo.InvariantCulture, out normalized)
                    && !double.IsInfinity(normalized) ? normalized : value;
#endif
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.ToString("G15", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out normalized)
                && !double.IsInfinity(normalized) ? normalized : value;
        }

        private static bool TryGetWholeNumber(double value, out int number) {
            number = (int)Math.Round(value, MidpointRounding.AwayFromZero);
            return Math.Abs(value - number) < 0.0000001;
        }

        private bool TryGetWholeNumberArgument(string token, out int number) {
            number = 0;
            return TryEvaluateFormulaOrNumeric(token, out double value)
                && TryGetWholeNumber(value, out number);
        }

        private double ToExcelDateSerial(DateTime value) {
            return ExcelDateSystemConverter.ToSerial(value, _excelDocument.DateSystem);
        }

        private bool TryGetDateFromSerial(double value, out DateTime date) {
            date = default;
            try {
                date = ExcelDateSystemConverter.FromSerial(value, _excelDocument.DateSystem).Date;
                return true;
            } catch (ArgumentException) {
                return false;
            }
        }
    }
}
