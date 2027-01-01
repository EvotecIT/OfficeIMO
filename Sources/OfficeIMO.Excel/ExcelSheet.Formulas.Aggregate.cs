namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateAggregateValue(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 3 || tokens.Count > 255) return false;
            if (!TryReadAggregateOperand(tokens[0], out double functionNumber, out result) || result.IsError) return result.IsError;
            if (!TryReadAggregateOperand(tokens[1], out double optionNumber, out result) || result.IsError) return result.IsError;
            if (functionNumber < 1 || functionNumber >= 20 || optionNumber < 0 || optionNumber >= 8) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            int operation = (int)functionNumber;
            int option = (int)optionNumber;
            bool arrayForm = operation >= 14;
            if (arrayForm && tokens.Count != 4) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }

            var values = new List<FormulaArgumentValue>();
            int budget = MaxResolvedFormulaRangeCells;
            int afterData = arrayForm ? 3 : tokens.Count;
            FormulaHiddenRows hidden = (option & 1) != 0 ? FormulaHiddenRows.Ignore : FormulaHiddenRows.Include;
            for (int i = 2; i < afterData; i++) {
                if (!TryCollectAggregateData(tokens[i], arrayForm, hidden, (option & 4) == 0, values, ref budget, out result)) return false;
                if (result.IsError) return true;
            }

            if (values.Any(value => value.IsUnevaluatedFormulaCache)
                || !TryReadAggregateNumbers(operation, values, (option & 2) != 0, out List<double> numbers, out int populated, out result)) return false;
            if (result.IsError) return true;

            double rank = 0;
            if (arrayForm && (!TryReadAggregateOperand(tokens[3], out rank, out result) || result.IsError)) return result.IsError;
            result = CalculateAggregateValue(operation, rank, numbers, populated);
            return true;
        }

        private enum FormulaHiddenRows { Include, IgnoreFiltered, Ignore }

        // SUBTOTAL never sees a row its filter leaves out; 101-111 also skip the rows hidden by hand.
        private bool TryEvaluateSubtotalValue(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 2 || tokens.Count > 255) return false;
            if (!TryReadAggregateOperand(tokens[0], out double number, out result) || result.IsError) return result.IsError;
            int code = number is >= 1 and < 112 ? (int)number : 0;
            int operation = code % 100;
            if (operation is < 1 or > 11) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            var values = new List<FormulaArgumentValue>();
            int budget = MaxResolvedFormulaRangeCells;
            for (int i = 1; i < tokens.Count; i++) {
                if (!TryCollectAggregateData(tokens[i], arrayForm: false, code > 100 ? FormulaHiddenRows.Ignore : FormulaHiddenRows.IgnoreFiltered,
                    ignoreNested: true, values, ref budget, out result)) return false;
                if (result.IsError) return true;
            }
            if (!TryReadAggregateNumbers(operation, values, ignoreErrors: false, out List<double> numbers, out int populated, out result)) return false;
            if (!result.IsError) result = CalculateAggregateValue(operation, 0, numbers, populated);
            return true;
        }

        private static bool TryReadAggregateNumbers(int operation, List<FormulaArgumentValue> values, bool ignoreErrors,
            out List<double> numbers, out int populated, out FormulaArgumentValue error) {
            error = default;
            numbers = new List<double>(values.Count);
            populated = 0;
            foreach (FormulaArgumentValue value in values) {
                if (value.IsUnresolvedFormula) return false;
                if (value.IsError) {
                    if (ignoreErrors || operation == 2) continue;
                    if (operation != 3 && !error.IsError) error = value;
                }
                if (value.HasValue) populated++;
                if (!value.IsBoolean && value.IsNumericAggregateValue) numbers.Add(value.Number!.Value);
            }
            return true;
        }

        private bool TryReadAggregateOperand(string token, out double number, out FormulaArgumentValue error) {
            if (!string.IsNullOrWhiteSpace(token)) return TryFinancialScalar(token, out number, out error);
            number = 0;
            error = default;
            return true;
        }

        private bool TryCollectAggregateData(string token, bool arrayForm, FormulaHiddenRows hidden, bool ignoreNested,
            List<FormulaArgumentValue> values, ref int budget, out FormulaArgumentValue error) {
            error = default;
            TryGetFormulaSheetSpan(token, out _, out bool threeDimensional);
            if (threeDimensional) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (TryResolveFormulaRangeReferenceWithError(token, out ExcelSheet sheet, out int top, out int left,
                    out int bottom, out int right, out error)) {
                return TryCollectAggregateArea(sheet, top, left, bottom, right, hidden, ignoreNested, values, ref budget);
            }
            if (!error.IsError && TryResolveOperatorAreas(token, out List<FormulaArea> areas)) {
                foreach (FormulaArea area in areas)
                    if (!TryCollectAggregateArea(area.Sheet, area.Top, area.Left, area.Bottom, area.Right, hidden, ignoreNested, values, ref budget)) return false;
                return true;
            }
            if (error.IsError) return true;
            if (TryParseFormulaErrorLiteral(token.Trim(), out string errorCode)) {
                error = FormulaArgumentValue.Error(errorCode);
                return true;
            }
            if (!arrayForm && token.TrimStart().StartsWith("{", StringComparison.Ordinal)) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (arrayForm && TryEvaluateAggregateArray(token, budget, out FormulaArrayValue array)) {
                if (array.StoredValues.Length > budget) return false;
                budget -= array.StoredValues.Length;
                values.AddRange(GetAggregateValues(CreateRangeValues(array.StoredValues, array.Rows, array.Columns)));
                return true;
            }
            if (!TryResolveFormulaArgument(token, out FormulaArgumentValue scalar) || scalar.IsUnresolvedFormula) return false;
            error = scalar.IsError ? scalar : FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        private bool TryCollectAggregateArea(ExcelSheet sheet, int top, int left, int bottom, int right, FormulaHiddenRows hidden, bool ignoreNested,
            List<FormulaArgumentValue> values, ref int budget) {
            // A link stores neither hidden rows nor formulas, so the saved result stays. Excel reads open workbooks only here.
            if (sheet._linkedSheet != null) return false;
            if (hidden == FormulaHiddenRows.Include) return TryCollectAggregateRows(sheet, top, left, bottom, right, ignoreNested, values, ref budget);
            // Hidden rows are left out before anything in them is calculated.
            int first = top, last = GetStoredRangeBottom(sheet, top, left, bottom, right);
            for (int row = top; row <= last; row++) {
                if (sheet.TryGetRowElement(row, left)?.Hidden != true || hidden != FormulaHiddenRows.Ignore && !IsFilteredRow(sheet, row)) continue;
                if (first < row && !TryCollectAggregateRows(sheet, first, left, row - 1, right, ignoreNested, values, ref budget)) return false;
                first = row + 1;
            }
            return first > bottom || TryCollectAggregateRows(sheet, first, left, bottom, right, ignoreNested, values, ref budget);
        }

        private bool TryCollectAggregateRows(ExcelSheet sheet, int top, int left, int bottom, int right, bool ignoreNested,
            List<FormulaArgumentValue> values, ref int budget) {
            if (!TryReadFormulaRangeValues(sheet, top, left, bottom, right, out var cells, ref budget)) return false;
            IReadOnlyList<FormulaArgumentValue> stored = GetAggregateValues(cells);
            if (!ignoreNested) {
                values.AddRange(stored);
                return true;
            }
            int columns = right - left + 1;
            for (int cell = 0; cell < stored.Count; cell++) {
                // Subtotals inside the range are already part of the values they add up.
                if (!(stored[cell].HasValue && IsNestedAggregate(sheet, top + cell / columns, left + cell % columns))) values.Add(stored[cell]);
            }
            return true;
        }

        /// <summary>Whether an active worksheet or table filter covers a hidden row, which is then the one that hid it.</summary>
        private bool IsFilteredRow(ExcelSheet sheet, int row) {
            Dictionary<Uri, List<(int First, int Last)>>? known = _formulaCalculationContext is { IsDisposed: false } context ? context.FilteredRows : null;
            if (known == null || !known.TryGetValue(sheet.FormulaSheetKey, out List<(int First, int Last)>? filters)) {
                filters = sheet.GetAutoFilters().Where(filter => filter.Columns.Any(column => column.Kind != ExcelAutoFilterCriteriaKind.Unsupported))
                    .Select(filter => (filter.StartRow + 1, filter.EndRow)).ToList();
                if (known != null) known[sheet.FormulaSheetKey] = filters;
            }
            return filters.Any(filter => row >= filter.First && row <= filter.Last);
        }

        private bool TryEvaluateAggregateArray(string token, int resultBudget, out FormulaArrayValue array) {
            if (GetArrayOperatorPlan(token, allowComparisons: true) is not ScalarExpressionNode operators)
                return TryEvaluateArrayValue(token, 0, out array);
            int budget = resultBudget * 4;
            int textBudget = ArrayOperatorTextBudget;
            return TryEvaluateArrayOperatorPlan(operators, ref budget, ref textBudget, out array, collapseAdditionNoise: true);
        }

        private bool IsNestedAggregate(ExcelSheet sheet, int row, int column) {
            ExcelFormulaCell cell = sheet.GetFormulaCell(row, column);
            if (!cell.HasFormula) return false;
            string formula = sheet.ResolveCellFormulaText(cell,
                cell.FormulaKind == ExcelFormulaKind.Shared && string.IsNullOrEmpty(cell.FormulaText)
                    ? GetFormulaEvaluationSharedDefinitions(sheet) : null);
            if (formula.IndexOf("SUBTOTAL", StringComparison.OrdinalIgnoreCase) < 0
                && formula.IndexOf("AGGREGATE", StringComparison.OrdinalIgnoreCase) < 0) return false;
            foreach (ExcelFormulaSyntaxNode node in ExcelFormulaSyntaxTree.Parse(formula).Nodes) {
                if (node is not ExcelFormulaFunctionSyntax function) continue;
                if (function.Name.Equals("SUBTOTAL", StringComparison.OrdinalIgnoreCase)
                    || function.Name.Equals("AGGREGATE", StringComparison.OrdinalIgnoreCase)
                    || function.Name.Equals("_xlfn.AGGREGATE", StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private static FormulaArgumentValue CalculateAggregateValue(int operation, double rank, List<double> numbers, int populated) {
            int count = numbers.Count;
            if (operation == 2) return FormulaArgumentValue.FromNumber(count);
            if (operation == 3) return FormulaArgumentValue.FromNumber(populated);
            if (count == 0) {
                if (operation is 4 or 5 or 6 or 9) return FormulaArgumentValue.FromNumber(0);
                return FormulaArgumentValue.Error(operation is 1 or 7 or 8 or 10 or 11 ? "#DIV/0!" : operation == 13 ? "#N/A" : "#NUM!");
            }
            if (count == 1 && operation is 7 or 10) return FormulaArgumentValue.Error("#DIV/0!");
            double value;
            switch (operation) {
                case 1: value = numbers.Average(); break;
                case 4: value = numbers.Max(); break;
                case 5: value = numbers.Min(); break;
                case 6: value = numbers.Aggregate(1d, (product, number) => product * number); break;
                case 7: value = Math.Sqrt(CalculateVariance(numbers, sample: true)); break;
                case 8: value = Math.Sqrt(CalculateVariance(numbers, sample: false)); break;
                case 9: value = numbers.Sum(); break;
                case 10: value = CalculateVariance(numbers, sample: true); break;
                case 11: value = CalculateVariance(numbers, sample: false); break;
                case 12: value = CalculatePercentileInclusive(numbers, 0.5); break;
                case 13:
                    if (!TryCalculateModeSingle(numbers, out value)) return FormulaArgumentValue.Error("#N/A");
                    break;
                case 14:
                case 15:
                    if (rank < 1 || rank > count) return FormulaArgumentValue.Error("#NUM!");
                    numbers.Sort();
                    int index = operation == 14 ? (int)(count - rank) : (int)(rank - 1);
                    value = numbers[index];
                    break;
                default:
                    double percentile = operation is 17 or 19 ? Math.Truncate(rank) / 4 : rank;
                    if (percentile < 0 || percentile > 1) return FormulaArgumentValue.Error("#NUM!");
                    if (operation is 18 or 19) {
                        if (percentile <= 0 || percentile >= 1 || !TryCalculatePercentileExclusive(numbers, percentile, out value))
                            return FormulaArgumentValue.Error("#NUM!");
                    } else {
                        value = CalculatePercentileInclusive(numbers, percentile);
                    }
                    break;
            }
            return IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
        }
    }
}
