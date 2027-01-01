namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private readonly record struct FormulaDatabaseRange(ExcelSheet Sheet, int Top, int Left, int Bottom, int Right, int LogicalBottom) {
            /// <summary>The rows to read: the last of them stands for the blank rows down to <see cref="LogicalBottom"/>.</summary>
            internal int RowCount => Bottom - Top + 1;
            internal int ColumnCount => Right - Left + 1;
        }

        private static bool IsDatabaseFunction(string function) => function is "DSUM" or "DAVERAGE" or "DCOUNT"
            or "DCOUNTA" or "DGET" or "DMAX" or "DMIN" or "DPRODUCT" or "DSTDEV" or "DSTDEVP" or "DVAR" or "DVARP";

        private bool TryEvaluateDatabaseFunction(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 3) return false;
            if (!TryResolveDatabaseRange(tokens[0], out var database, out result) || result.IsError) return result.IsError;
            if (!TryResolveDatabaseRange(tokens[2], out var criteria, out result) || result.IsError) return result.IsError;
            if (criteria.RowCount < 2) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if ((long)database.RowCount * (criteria.RowCount - 1) * criteria.ColumnCount > MaxFormulaArrayCells) return false;

            var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int column = database.Left; column <= database.Right; column++) {
                FormulaArgumentValue header = ResolveFormulaDependency(database.Sheet, database.Top, column);
                if (!IsEvaluatedDatabaseOperand(header)) return false;
                if (header.Text is string name && !header.IsError && !headers.ContainsKey(name))
                    headers.Add(name, column);
            }
            bool countingRows = (function is "DCOUNT" or "DCOUNTA") && string.IsNullOrWhiteSpace(tokens[1]);
            int field = 0;
            if (!countingRows && (!TryResolveDatabaseField(tokens[1], database, headers, out field, out result) || result.IsError))
                return result.IsError;
            if (!TryReadDatabaseCriteria(criteria, headers, out var conditions)) return false;

            // A computed criterion can tell blank records apart, so those that count are matched one by one.
            if ((countingRows || function == "DGET") && conditions.Any(and => and.Any(condition => condition.Expression != null))) {
                database = database with { Bottom = database.LogicalBottom };
                if ((long)database.RowCount * (criteria.RowCount - 1) * criteria.ColumnCount > MaxFormulaArrayCells) return false;
            }

            int matchedRows = 0, populated = 0;
            FormulaArgumentValue firstError = default, selected = default;
            var numbers = new List<double>();
            for (int row = database.Top + 1; row <= database.Bottom; row++) {
                if (!TryMatchDatabaseRow(database, row, conditions, criteria.Sheet, out bool matches)) return false;
                if (!matches) continue;
                matchedRows += row == database.Bottom ? database.LogicalBottom - row + 1 : 1;
                if (countingRows) continue;
                FormulaArgumentValue value = ResolveFormulaDependency(database.Sheet, row, field);
                if (!IsEvaluatedDatabaseOperand(value)) return false;
                if (!value.HasValue) continue;
                populated++;
                selected = value;
                if (value.IsError && !firstError.IsError) firstError = value;
                if (value.IsNumericAggregateValue && !value.IsBoolean) numbers.Add(value.Number!.Value);
            }

            if (_formulaEvaluationDepthFrames is { Count: > 0 } frames && frames.Peek().UsedUnevaluatedFormulaCache) return false;
            result = EvaluateDatabaseAggregate(function, matchedRows, populated, countingRows, numbers, selected, firstError);
            return true;
        }

        private bool TryResolveDatabaseRange(string token, out FormulaDatabaseRange range, out FormulaArgumentValue error) {
            range = default;
            string reference = token.Trim();
            if (reference.EndsWith("[]", StringComparison.Ordinal)) reference = reference.Substring(0, reference.Length - 2);
            if (TryResolveFormulaRangeReferenceWithError(reference, out ExcelSheet sheet, out int top, out int left,
                out int bottom, out int right, out error)) {
                // Like the criteria functions, these read open workbooks only.
                if (sheet._linkedSheet != null) return false;
                int logicalBottom = bottom;
                bottom = GetStoredRangeBottom(sheet, top, left, bottom, right);
                if (!TryGetFormulaRangeCellCount(top, left, bottom, right, out _)) return false;
                range = new FormulaDatabaseRange(sheet, top, left, bottom, right, logicalBottom);
                return true;
            }
            if (error.IsError) return true;
            if (TryResolveFormulaArgument(token, out FormulaArgumentValue value) && IsEvaluatedDatabaseOperand(value)) {
                error = value.IsError ? value : FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (!TryParseStructuredTableReference(token, out _, out _)) return false;
            error = FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        private bool TryResolveDatabaseField(string token, FormulaDatabaseRange database, Dictionary<string, int> headers,
            out int column, out FormulaArgumentValue error) {
            column = 0;
            error = default;
            if (!TryResolveFormulaValueArgument(token, out FormulaArgumentValue value) || !IsEvaluatedDatabaseOperand(value)) return false;
            if (value.IsError) { error = value; return true; }
            if (value.IsNumericAggregateValue && !value.IsBoolean) {
                double index = Math.Truncate(value.Number!.Value);
                if (index >= 1 && index <= database.ColumnCount) {
                    column = database.Left + (int)index - 1;
                    return true;
                }
            } else if (value.Text is string text && headers.TryGetValue(text, out column)) {
                return true;
            }

            error = FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        private static bool IsEvaluatedDatabaseOperand(FormulaArgumentValue value) => !value.IsUnresolvedFormula && !value.IsUnevaluatedFormulaCache;

        private static FormulaArgumentValue EvaluateDatabaseAggregate(string function, int matchedRows, int populated, bool countingRows,
            List<double> numbers, FormulaArgumentValue selected, FormulaArgumentValue firstError) {
            if (function == "DCOUNT") return FormulaArgumentValue.FromNumber(countingRows ? matchedRows : numbers.Count);
            if (function == "DCOUNTA") return FormulaArgumentValue.FromNumber(countingRows ? matchedRows : populated);
            if (function == "DGET") {
                // A matching record with an empty field gives no value.
                if (populated > 1) return FormulaArgumentValue.Error("#NUM!");
                return populated == 0 ? FormulaArgumentValue.Error("#VALUE!") : selected.AsScalarValue();
            }
            if (firstError.IsError) return firstError;
            bool sample = function is "DSTDEV" or "DVAR";
            bool deviation = function is "DSTDEV" or "DSTDEVP";
            bool variance = deviation || function is "DVAR" or "DVARP";
            if ((variance || function == "DAVERAGE") && numbers.Count < (sample ? 2 : 1))
                return FormulaArgumentValue.Error("#DIV/0!");
            if (numbers.Count == 0) return FormulaArgumentValue.FromNumber(0);
            double value = function switch {
                "DSUM" => numbers.Sum(),
                "DAVERAGE" => numbers.Average(),
                "DMAX" => numbers.Max(),
                "DMIN" => numbers.Min(),
                "DPRODUCT" => numbers.Aggregate(1d, (product, number) => product * number),
                _ => CalculateVariance(numbers, sample)
            };
            if (deviation) value = Math.Sqrt(value);
            return IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
        }
    }
}
