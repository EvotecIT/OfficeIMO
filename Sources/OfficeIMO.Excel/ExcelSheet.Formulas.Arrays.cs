namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static System.Runtime.CompilerServices.ConditionalWeakTable<FormulaEvaluationResults, ArrayCalculationContext> ArrayCalculationContexts =>
            ArrayCalculationContextStore.Contexts;

        // A holder keeps the table out of the sheet's static constructor.
        private static class ArrayCalculationContextStore {
            internal static readonly System.Runtime.CompilerServices.ConditionalWeakTable<FormulaEvaluationResults, ArrayCalculationContext> Contexts = new();
        }

        private sealed class ArrayCalculationContext {
            internal readonly Dictionary<string, FixedArraySheetIndex> Sheets = new Dictionary<string, FixedArraySheetIndex>(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<long, FormulaArrayValue> Results = new Dictionary<long, FormulaArrayValue>();
            internal readonly Dictionary<long, DynamicArrayPlan> DynamicPlans = new Dictionary<long, DynamicArrayPlan>();
        }

        private bool TryGetCalculatedArray(ExcelFormulaCell cell, out FormulaArrayValue array) {
            array = null!;
            return cell.FormulaKind == ExcelFormulaKind.Array && _formulaEvaluationCache != null && cell.Reference is string reference
                && ArrayCalculationContexts.GetOrCreateValue(_formulaEvaluationCache).Results.TryGetValue(
                    GetFormulaEvaluationCacheKey(reference), out array!);
        }

        private sealed class FixedArraySheetIndex {
            internal readonly Dictionary<long, FormulaArgumentValue> DynamicCells = new Dictionary<long, FormulaArgumentValue>();
            internal readonly HashSet<long> DynamicRetiredCells = new HashSet<long>();
            internal bool PlanningDynamicOwners;
            internal bool DynamicOwnersPlanned;
            internal int DynamicOwnerProbeDepth;
            internal bool DynamicOwnerProbePending;
            internal IReadOnlyList<FixedArrayOwner>? DeferredDynamicOwners;
            internal readonly List<FixedArrayOwner> Owners = new List<FixedArrayOwner>();
            internal readonly List<FixedArrayOwner> DynamicOwners = new List<FixedArrayOwner>();
            internal readonly Dictionary<ExcelFormulaCell, FixedArrayOwner> DynamicByCell = new Dictionary<ExcelFormulaCell, FixedArrayOwner>();
            internal List<ExcelFormulaCell> FormulaCells = new List<ExcelFormulaCell>();
            internal readonly Dictionary<long, ExcelFormulaCell> Cells = new Dictionary<long, ExcelFormulaCell>();
            internal bool IsExtentMeasured;
            internal int UsedRows { get; private set; }
            internal int UsedColumns { get; private set; }

            internal void IncludeInExtent(int row, int column) {
                UsedRows = Math.Max(UsedRows, row);
                UsedColumns = Math.Max(UsedColumns, column);
            }
        }

        private sealed class FixedArrayOwner {
            internal ExcelFormulaCell Cell;
            internal int Top, Left, Bottom, Right;
            internal bool Dynamic;
            internal ScalarExpressionNode? OperatorPlan;
            internal int? KnownRows, KnownColumns;
        }

        private bool TryResolveFixedArrayChild(int row, int column, out FormulaArgumentValue result) {
            result = default;
            FixedArraySheetIndex index = GetFixedArraySheetIndex();
            foreach (FixedArrayOwner owner in index.Owners) {
                if (row < owner.Top || row > owner.Bottom || column < owner.Left || column > owner.Right
                    || (row == owner.Top && column == owner.Left)) continue;
                result = TryEvaluateFormulaCellValue(owner.Cell, out _) && TryGetCalculatedArray(owner.Cell, out FormulaArrayValue evaluated)
                    ? evaluated.Values[(row - owner.Top) * evaluated.Columns + column - owner.Left]
                    : FormulaArgumentValue.UnresolvedFormula();
                return true;
            }
            return index.DynamicOwners.Count != 0 && TryResolveDynamicArrayChild(index, row, column, out result);
        }

        /// <param name="formulaCells">The sheet's formula cells in document order when the caller has just listed
        /// them; the index keeps that list rather than walking the worksheet again.</param>
        private FixedArraySheetIndex GetFixedArraySheetIndex(List<ExcelFormulaCell>? formulaCells = null) {
            var sheets = ArrayCalculationContexts.GetOrCreateValue(_formulaEvaluationCache!).Sheets;
            if (!sheets.TryGetValue(Name, out FixedArraySheetIndex? index)) {
                index = BuildFixedArraySheetIndex(formulaCells);
                sheets[Name] = index;
            }
            return index;
        }

        private FixedArraySheetIndex BuildFixedArraySheetIndex(List<ExcelFormulaCell>? formulaCells = null) {
            using var arrayFormula = new FormulaArrayModeScope(FormulaArrayMode.ArrayFormula);
            var index = new FixedArraySheetIndex();
            object? metadata = null;
            if (formulaCells != null) index.FormulaCells = formulaCells;
            // Array owners and formula cells are DOM cells, so the walk leaves stored cells where they are.
            foreach (ExcelFormulaCell candidate in formulaCells ?? EnumerateFormulaCells()) {
                if (formulaCells == null) index.FormulaCells.Add(candidate);
                if (candidate.FormulaKind == ExcelFormulaKind.Array
                    && TryFixedArrayBounds(candidate.FormulaReference ?? "",
                        out int top, out int left, out int bottom, out int right)) {
                    string formula = candidate.FormulaText ?? string.Empty;
                    bool dynamic = candidate.HasCellMetaIndex && IsDynamicArrayFormula(candidate, ref metadata);
                    bool supported = IsSupportedArrayExpression(formula);
                    ScalarExpressionNode? operatorPlan = dynamic && (!supported || formula.TrimStart().StartsWith("{", StringComparison.Ordinal))
                        ? GetArrayOperatorPlan(formula) : null;
                    // An array formula entered over several cells fills them all, even with one value.
                    if (!supported && operatorPlan == null && (dynamic || top == bottom && left == right) && !YieldsArray(formula)) continue;
                    var owner = new FixedArrayOwner { Cell = candidate, Top = top, Left = left,
                        Bottom = bottom, Right = right, Dynamic = dynamic, OperatorPlan = operatorPlan };
                    if (dynamic && ExcelFormulaExpressionParser.TryParseFunctionCall(formula, out var call)
                        && GetArrayFunctionName(call!.Name) == "SEQUENCE") {
                        IReadOnlyList<string> dimensions = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
                        owner.KnownRows = GetLiteralSequenceDimension(dimensions, 0, ExcelA1.MaxRows);
                        owner.KnownColumns = GetLiteralSequenceDimension(dimensions, 1, ExcelA1.MaxColumns);
                    }
                    (dynamic ? index.DynamicOwners : index.Owners).Add(owner);
                    if (dynamic) index.DynamicByCell.Add(candidate, owner);
                }
            }
            if (index.DynamicOwners.Count > 0)
                foreach (ExcelFormulaCell candidate in EnumerateStoredFormulaCells())
                    if (TryParseCellReference(candidate.Reference ?? "", out int row, out int column))
                        index.Cells[DynamicCellKey(row, column)] = candidate;
            return index;
        }
        private static long DynamicCellKey(int row, int column) => ((long)row << 15) | (uint)column;

        private static int? GetLiteralSequenceDimension(IReadOnlyList<string> tokens, int index, int limit) {
            if (index >= tokens.Count || string.IsNullOrWhiteSpace(tokens[index])) return 1;
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(tokens[index], System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture, out double size) && size >= 1 && size <= limit
                ? (int)size : null;
        }

        // Array-valued scalar expressions require a separate qualified contract.
        // The last stored row stands for every row after it, so an expression over whole columns
        // keeps only the used rows in memory. Values gives every element to code that needs them all.
        private sealed class FormulaArrayValue {
            private FormulaArgumentValue[]? _values;

            internal FormulaArrayValue(int rows, int columns, FormulaArgumentValue[] storedValues, bool isScalarArgument = false) {
                Rows = rows;
                Columns = columns;
                StoredValues = storedValues;
                IsScalarArgument = isScalarArgument;
            }
            internal int Rows { get; }
            internal int Columns { get; }
            internal int Length => Rows * Columns;
            internal FormulaArgumentValue First => StoredValues[0];
            internal FormulaArgumentValue[] StoredValues { get; }
            internal FormulaArgumentValue[] Values => _values ??= StoredValues.Length == Length ? StoredValues : Expand();
            internal bool IsScalarArgument { get; }

            internal FormulaArgumentValue At(int row, int column) =>
                StoredValues[Math.Min(row, StoredValues.Length / Columns - 1) * Columns + column];

            /// <summary>The leading rows that can differ when this operand is repeated or extended to a number of rows.</summary>
            internal int GetStoredRows(int rows) => Rows == 1 ? 1 : Rows < rows ? Rows + 1 : StoredValues.Length / Columns;

            private FormulaArgumentValue[] Expand() {
                var values = new FormulaArgumentValue[Length];
                StoredValues.CopyTo(values, 0);
                for (int index = StoredValues.Length; index < values.Length; index += Columns)
                    Array.Copy(StoredValues, StoredValues.Length - Columns, values, index, Columns);
                return values;
            }

            internal FormulaArrayValue WithUnevaluatedFormulaCache() {
                var values = new FormulaArgumentValue[StoredValues.Length];
                for (int index = 0; index < values.Length; index++)
                    values[index] = StoredValues[index].WithUnevaluatedFormulaCache();
                return new FormulaArrayValue(Rows, Columns, values, IsScalarArgument);
            }
        }

        private bool TryEvaluateAuthoredFormulaCell(ExcelFormulaCell cell, string formula, out FormulaArgumentValue result) {
            result = default;
            if (cell.FormulaKind != ExcelFormulaKind.Array)
                return TryEvaluateFormulaValue(formula, out result);
            FixedArrayOwner? dynamicOwner = null;
            if (cell.HasCellMetaIndex && _formulaEvaluationCache != null)
                GetFixedArraySheetIndex().DynamicByCell.TryGetValue(cell, out dynamicOwner);
            if (dynamicOwner == null && !IsSupportedArrayExpression(formula) && !YieldsArray(formula)) {
                if (!TryEvaluateFormulaValue(formula, out result)) return false;
                object? metadata = null;
                return !TryFixedArrayBounds(cell.FormulaReference ?? string.Empty, out int top, out int left, out int bottom, out int right)
                    || top == bottom && left == right || cell.HasCellMetaIndex && IsDynamicArrayFormula(cell, ref metadata)
                    || TryGetFormulaArrayCellCount(top, left, bottom, right, out _)
                        && TryPublishFixedArray(cell, formula, new FormulaArrayValue(1, 1, new[] { NormalizeLookupResult(result) }), top, left, bottom, right, out result);
            }
            FormulaArgumentValue previousError = _formulaReferenceError;
            _formulaReferenceError = default;
            try {
                return TryEvaluateAuthoredArrayFormulaCell(cell, formula, dynamicOwner, out result);
            } finally {
                _formulaReferenceError = previousError;
            }
        }

        private bool TryEvaluateAuthoredArrayFormulaCell(ExcelFormulaCell cell, string formula, FixedArrayOwner? dynamicOwner,
            out FormulaArgumentValue result) {
            result = default;
            string? reference = cell.FormulaReference;
            if (reference == null || !TryFixedArrayBounds(reference,
                out int r1, out int c1, out int r2, out int c2)
                || !TryParseCellReference(cell.Reference ?? "", out int row, out int column)
                || row != r1 || column != c1
                || !TryGetFormulaArrayCellCount(r1, c1, r2, c2, out _)) return false;
            FormulaArrayValue array;
            if (dynamicOwner?.OperatorPlan is ScalarExpressionNode operators) {
                // Charge inputs and each intermediate vector against the same finite budget.
                int budget = MaxResolvedFormulaRangeCells * 4;
                int textBudget = ArrayOperatorTextBudget;
                if (!TryEvaluateArrayOperatorPlan(operators, ref budget, ref textBudget, out array,
                    collapseAdditionNoise: true)) return false;
            } else if (!TryEvaluateArrayValue(formula, 0, out array)) {
                return false;
            }
            // A chain that is unwinding calculates this formula again once its dependency has a value.
            if (_formulaEvaluationGuardState?.Suspended != null) return false;
            if (_formulaEvaluationDepthFrames?.Count > 0
                && _formulaEvaluationDepthFrames.Peek().UsedUnevaluatedFormulaCache)
                array = array.WithUnevaluatedFormulaCache();
            // These are formula-cell outputs, not source references. Publish zero
            // for every blank member so dependencies and serialized caches agree.
            // The expression's own array can be a range that other formulas share, so the output is a copy.
            var output = new FormulaArgumentValue[array.StoredValues.Length];
            for (int index = 0; index < output.Length; index++) {
                output[index] = NormalizeLookupResult(array.StoredValues[index]);
                if (!TryNormalizeFormulaResult(ref output[index])) return false;
            }
            array = new FormulaArrayValue(array.Rows, array.Columns, output, array.IsScalarArgument);
            if (dynamicOwner != null) return TryPlanDynamicArray(dynamicOwner, array, out result);
            return TryPublishFixedArray(cell, formula, array, r1, c1, r2, c2, out result);
        }

        /// <summary>Lays a result over the cells of its array formula, unless one of them holds another formula or is merged.</summary>
        private bool TryPublishFixedArray(ExcelFormulaCell cell, string formula, FormulaArrayValue array, int r1, int c1, int r2, int c2,
            out FormulaArgumentValue result) {
            result = default;
            if (array.Rows != r2 - r1 + 1 || array.Columns != c2 - c1 + 1) array = FitFixedArray(formula, array, r2 - r1 + 1, c2 - c1 + 1);
            // Imported or subsequently edited ranges can contain another formula.
            // Never replace that formula with an array cache.
            IEnumerable<ExcelFormulaCell> formulaCells = _formulaEvaluationCache == null
                ? EnumerateFormulaCells()
                : GetFixedArraySheetIndex().FormulaCells;
            foreach (ExcelFormulaCell occupied in formulaCells) {
                if (occupied.Equals(cell) || !occupied.HasFormula) continue;
                if (TryParseCellReference(occupied.Reference ?? "", out int rr, out int cc)
                    && rr >= r1 && rr <= r2 && cc >= c1 && cc <= c2) return false;
            }
            foreach (string mergedRange in EnumerateMergedRanges()) {
                // A formula of one cell may sit in the visible cell of a merged range.
                if (TryFixedArrayBounds(mergedRange, out int mr1, out int mc1, out int mr2, out int mc2)
                    && (r1, c1, r2, c2) != (mr1, mc1, mr1, mc1) && RangesOverlapInclusive((r1, c1, r2, c2), (mr1, mc1, mr2, mc2))) return false;
            }
            result = array.First;
            if (_formulaEvaluationCache != null)
                ArrayCalculationContexts.GetOrCreateValue(_formulaEvaluationCache).Results[
                    GetFormulaEvaluationCacheKey(cell.Reference!)] = array;
            return true;
        }

        private static bool TryFixedArrayBounds(string reference, out int top, out int left, out int bottom, out int right) {
            reference = reference.Replace("$", "");
            if (ExcelA1.TryParseRange(reference, out top, out left, out bottom, out right)) return true;
            if (TryParseCellReference(reference, out top, out left)) { bottom = top; right = left; return true; }
            bottom = right = 0;
            return false;
        }

        private static bool IsSupportedArrayCall(string expression) {
            if (!ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)) return false;
            string name = GetArrayFunctionName(call!.Name);
            return ExcelFormulaCapabilities.IsArrayFunction(name) || name is "INDEX" or "XLOOKUP" or "REPLACE" or "MOD" or "XMATCH" or "VALUE"
                || IsInformationProjection(name)
                || IsLegacyCharacterFunction(name)
                || IsTrimRangeFunction(name)
                || IsRegexTextFunction(name);
        }

        private bool IsSupportedArrayExpression(string expression) {
            if (TryGetSpillAnchorOperand(expression, out _) || IsSupportedArrayCall(expression)
                || IsConditionalArrayCall(expression) || expression.TrimStart().StartsWith("{", StringComparison.Ordinal)
                || ExcelFormulaExpressionParser.TryParseComparison(expression, out _)
                || expression.IndexOf('(') >= 0 && TryGetLambdaInvocation(expression, out _, out _)) return true;
            if (TryParseQualifiedFormulaRange(expression, out _, out _, out _, out _, out _)
                || TryParseQualifiedFormulaCellReference(expression, out _, out _, out _)) return true;
            return TrySplitQualifiedReference(expression, out _, out string name) && IsFormulaDefinedNameToken(name);
        }

        private static string GetArrayFunctionName(string name) {
            name = name.ToUpperInvariant();
            if (name.StartsWith("_XLFN.", StringComparison.Ordinal)) name = name.Substring(6);
            if (name.StartsWith("_XLWS.", StringComparison.Ordinal)) name = name.Substring(6);
            return name;
        }

        private bool TryEvaluateArrayValue(string expression, int depth, out FormulaArrayValue array,
            bool preserveScalarValue = false, bool preserveTransposeBlanks = false) {
            array = null!;
            if (!HasSufficientFormulaExecutionStack() || depth >= 32 || expression.Length > MaxSupportedFormulaLength) return false;
            if (TryGetSpillAnchorOperand(expression, out string anchor)) {
                if (TryResolveSpillReference(anchor, out _, out DynamicArrayPlan spill, out FormulaArgumentValue spillError)) {
                    var values = spill.Array!;
                    array = new FormulaArrayValue(values.Rows, values.Columns, (FormulaArgumentValue[])values.Values.Clone());
                    return true;
                }
                if (!spillError.IsError) return false;
                array = new FormulaArrayValue(1, 1, new[] { spillError }, isScalarArgument: true);
                return true;
            }
            if (_formulaLexicalScope != null && TryGetLexicalValue(expression, out FormulaLexicalValue lexical)
                && !lexical.Reference.HasValue) {
                array = lexical.Array ?? new FormulaArrayValue(1, 1, new[] {
                    lexical.Scalar.HasValue || preserveScalarValue ? lexical.Scalar : FormulaArgumentValue.FromNumber(0)
                }, isScalarArgument: true);
                return true;
            }
            if (expression.TrimStart().StartsWith("{", StringComparison.Ordinal)) {
                int budget = MaxResolvedFormulaRangeCells;
                if (TryResolveFormulaArrayConstant(expression, ref budget, out array)) return true;
            }
            if (ExcelFormulaExpressionParser.TryParseComparison(expression, out ExcelFormulaBinaryExpressionSyntax? comparison)) {
                if (!TryEvaluateArrayOperand(comparison!.Left, depth + 1, out FormulaArrayValue left)
                    || !TryEvaluateArrayOperand(comparison.Right, depth + 1, out FormulaArrayValue right)) return false;
                int budget = MaxResolvedFormulaRangeCells, textBudget = 0;
                return TryApplyArrayBinary(left, comparison.Operator, right, ref budget, ref textBudget, out array,
                    collapseAdditionNoise: false, allowScalarTextTruncation: false);
            }
            ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call);
            string function = call == null ? string.Empty : GetArrayFunctionName(call.Name);
            if (call != null && t_formulaArrayMode == FormulaArrayMode.Ordinary
                && GetArgumentArrayMode(function) is FormulaArrayMode argumentMode and not FormulaArrayMode.Ordinary) {
                using var argumentScope = new FormulaArrayModeScope(argumentMode);
                return TryEvaluateArrayValue(expression, depth, out array, preserveScalarValue, preserveTransposeBlanks);
            }
            if (call != null && HasUnsettledArrayArgument(function, call.Arguments)) return false;
            if (function == "LET") return TryEvaluateLetArray(call!.Arguments, depth, out array, preserveScalarValue);
            if (IsLambdaArrayFunction(function)) return TryEvaluateLambdaArrayFunction(function, call!.Arguments, depth, out array);
            if (IsGroupAggregationFunction(function)) return TryEvaluateGroupAggregation(function, call!.Arguments, depth, out array);
            if (function == "LAMBDA") {
                array = ArrayError("#CALC!");
                return true;
            }
            if ((call == null || !call.IsBuiltIn) && expression.IndexOf('(') >= 0
                && TryGetLambdaInvocation(expression, out FormulaLambda lambda, out string lambdaArguments))
                return TryEvaluateLambdaArrayResult(lambda, lambdaArguments, depth, out array);
            if (function == "REPLACE" && !SplitFormulaArguments(call!.Arguments, preserveEmpty: true).Skip(1).Any(token => OperandYieldsArray(token, 0)))
                return TryEvaluateArrayReplaceText(call!.Arguments, depth, out array);
            if (function is "N" or "T" && HasReferenceList(function, call!.Arguments))
                return TryEvaluateElementwiseCall(call.Name, function, SplitFormulaArguments(call.Arguments, preserveEmpty: true), depth, out array);
            if (IsInformationProjection(function)) return TryEvaluateInformationArray(function, call!.Arguments, depth, out array);
            if (IsLegacyCharacterFunction(function)) return TryEvaluateLegacyCharacterArray(function, call!.Arguments, depth, out array);
            if (IsTrimRangeFunction(function)) return TryEvaluateTrimRange(call!, depth, out array);
            if (function == "IF") return TryEvaluateIfArray(call!.Arguments, depth, out array);
            if (function == "CHOOSE" && YieldsArray(expression)) return TryEvaluateChooseArray(call!.Arguments, depth, out array);
            if (function == "MOD") return TryEvaluateArrayMod(call!.Arguments, depth, out array);
            if (IsRegexTextFunction(function)) return TryEvaluateRegexTextArray(function, call!.Arguments, depth, out array);
            if (function == "VALUE") return TryEvaluateValueConversionArray(call!.Arguments, depth, out array);
            if (function == "INDEX") {
                return TryEvaluateIndexArray(call!.Arguments, depth, out array)
                    || TrySelectIndexSource(call.Arguments, out FormulaLookupSource selected) && TryMaterializeLookupArray(selected, out array);
            }
            if (function is "XLOOKUP" or "XMATCH") {
                IReadOnlyList<string> searchArgs = SplitFormulaArguments(call!.Arguments, preserveEmpty: true);
                if (TryEvaluateRegexLookupArray(function, call.Arguments, searchArgs, depth, out array)) return true;
                if (function == "XLOOKUP") {
                    FormulaArgumentValue? lookup = null;
                    if (HasElementwiseArray(function, searchArgs)) {
                        if (!TryEvaluateArrayOperand(searchArgs[0], depth + 1, out FormulaArrayValue lookups)) return false;
                        if (lookups.Length != 1) return TryEvaluateElementwiseCall(call.Name, function, searchArgs, depth, out array);
                        // One lookup value, such as INDEX gives, returns its whole row or column.
                        lookup = lookups.First;
                    }
                    return TrySelectXLookupSource(searchArgs, out FormulaLookupSource selected, lookup)
                        && TryMaterializeLookupArray(selected, out array);
                }
            }
            if (TryResolveFormulaRangeReference(expression, out ExcelSheet sheet,
                out int r1, out int c1, out int r2, out int c2)) {
                int budget = MaxResolvedFormulaRangeCells;
                if (!TryGetFormulaRangeCellCount(r1, c1, r2, c2, out _)
                    || !TryReadFormulaRangeValues(sheet, r1, c1, r2, c2, out IReadOnlyList<FormulaArgumentValue> values, ref budget)
                    || ContainsUnresolvedFormula(values)) return false;
                array = CreateRangeArray(values, r2 - r1 + 1, c2 - c1 + 1);
                return true;
            }
            if (call == null || !ExcelFormulaCapabilities.IsArrayFunction(function)) {
                if (call == null && TryResolveDefinedNameArray(expression, depth, out array, preserveScalarValue)) return true;
                if (call == null && GetArrayOperatorPlan(expression, allowComparisons: true) is { } operators) {
                    int budget = MaxResolvedFormulaRangeCells * 4, textBudget = ArrayOperatorTextBudget;
                    return TryEvaluateArrayOperatorPlan(operators, ref budget, ref textBudget, out array,
                        collapseAdditionNoise: true, depth: depth + 1);
                }
                if (call != null && function is "ROW" or "COLUMN" && YieldsArray(expression))
                    return TryEvaluateReferencePositions(function == "ROW", call!.Arguments, out array);
                if (call != null) {
                    IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
                    if (HasElementwiseArray(function, tokens))
                        return TryEvaluateElementwiseCall(call.Name, function, tokens, depth, out array);
                }
                if (!TryResolveFormulaArgument(expression, out FormulaArgumentValue scalar) || scalar.IsUnresolvedFormula) return false;
                // SUMPRODUCT retains blank scalar arguments, including named expressions.
                // Array-producing calls still apply their ordinary element conversion.
                array = new FormulaArrayValue(1, 1,
                    new[] { scalar.HasValue || preserveScalarValue ? scalar : new FormulaArgumentValue(0, null) }, isScalarArgument: true);
                return true;
            }
            if (IsArrayShapingFunction(function)) return TryEvaluateArrayShaping(function, call!.Arguments, depth, out array, preserveTransposeBlanks);
            if (function == "RANDARRAY")
                return TryEvaluateRandomArray(SplitFormulaArguments(call!.Arguments, preserveEmpty: true), out array);
            if (function == "FREQUENCY") return TryEvaluateFrequency(call!.Arguments, out array);
            if (function == "MODE.MULT") return TryEvaluateModeMultiple(call!.Arguments, out array);
            if (IsMatrixArrayFunction(function)) return TryEvaluateMatrixArrayFunction(function, call!.Arguments, depth, out array);
            if (function[0] == 'G' && IsGammaFunction(function)) return TryEvaluateGammaArray(function, call!.Arguments, depth, out array);
            // An omitted SEQUENCE dimension keeps its position: SEQUENCE(,3) is one row of three columns.
            if (function == "SEQUENCE") return TryEvaluateSequence(SplitFormulaArguments(call!.Arguments, preserveEmpty: true), out array);
            var args = SplitFormulaArguments(call!.Arguments, preserveEmpty: true);
            if (args.Count < 1 || !TryEvaluateArrayValue(args[0], depth + 1, out FormulaArrayValue input)) return false;
            // SORT(FILTER(...)) without a match is the error FILTER gives, which IFERROR can then replace.
            if (input.IsScalarArgument && input.First.IsError && !input.First.IsUnevaluatedFormulaCache) {
                array = input;
                return args.Count <= (function == "SORT" ? 4 : 3) && (function != "FILTER" || args.Count > 1) && CanEvaluateArguments(args, 1, depth);
            }
            if (function == "FILTER") return TryEvaluateArrayFilter(args, input, depth, out array);
            if (function == "SORT") return TryEvaluateArraySort(args, input, out array);
            if (function == "UNIQUE") return TryEvaluateArrayUnique(args, input, out array);
            return false;
        }

        private bool TryArrayNumber(IReadOnlyList<string> args, int index, double fallback, out double number) =>
            TryArrayNumber(args, index, fallback, out number, out FormulaArgumentValue error) && !error.IsError;

        private bool TryArrayNumber(IReadOnlyList<string> args, int index, double fallback, out double number,
            out FormulaArgumentValue error) {
            number = fallback;
            error = default;
            if (index >= args.Count || string.IsNullOrWhiteSpace(args[index])) return true;
            if (!TryResolveFormulaValueArgument(args[index], out FormulaArgumentValue value)) return false;
            if (value.IsError) {
                if (value.IsUnevaluatedFormulaCache) return false;
                error = value;
                return true;
            }
            if (value.Number.HasValue) number = value.Number.Value;
            else if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out number)) return false;
            return !double.IsNaN(number) && !double.IsInfinity(number);
        }

        private bool TryEvaluateSequence(IReadOnlyList<string> args, out FormulaArrayValue array) {
            array = null!;
            if (args.Count < 1 || args.Count > 4
                || !TryArrayNumber(args, 0, 1, out double rows, out FormulaArgumentValue rowError)
                || !TryArrayNumber(args, 1, 1, out double columns, out FormulaArgumentValue columnError)
                || !TryArrayNumber(args, 2, 1, out double start, out FormulaArgumentValue startError)
                || !TryArrayNumber(args, 3, 1, out double step, out FormulaArgumentValue stepError)) return false;
            string? error = rowError.ErrorCode ?? columnError.ErrorCode ?? startError.ErrorCode ?? stepError.ErrorCode;
            if (error != null) {
                array = ArrayError(error);
                return true;
            }
            rows = Math.Truncate(rows);
            columns = Math.Truncate(columns);
            if (rows < 1 || columns < 1) {
                array = ArrayError(rows < 0 || columns < 0 ? "#VALUE!" : "#CALC!");
                return true;
            }
            if (rows > ExcelA1.MaxRows || columns > ExcelA1.MaxColumns || rows * columns > MaxFormulaArrayCells) return false;
            var values = new FormulaArgumentValue[(int)(rows * columns)];
            for (int i = 0; i < values.Length; i++) {
                double value = start + i * step;
                if (double.IsInfinity(value) || double.IsNaN(value)) {
                    array = ArrayError("#NUM!");
                    return true;
                }
                values[i] = new FormulaArgumentValue(value, null);
            }
            array = new FormulaArrayValue((int)rows, (int)columns, values);
            return true;
        }

        // A calculation that failed as a whole is one error value, not an array holding an error.
        private static FormulaArrayValue ArrayError(string error) =>
            new FormulaArrayValue(1, 1, new[] { FormulaArgumentValue.Error(error) }, isScalarArgument: true);

        private bool TryEvaluateArrayFilter(IReadOnlyList<string> args, FormulaArrayValue input,
            int depth, out FormulaArrayValue array) {
            array = null!;
            if (args.Count < 2 || args.Count > 3
                || !TryEvaluateArrayValue(args[1], depth + 1, out FormulaArrayValue include)) return false;
            bool byRows = include.Columns == 1 && include.Rows == input.Rows;
            bool byColumns = include.Rows == 1 && include.Columns == input.Columns;
            if (!byRows && !byColumns) { array = ArrayError("#VALUE!"); return true; }
            var selected = new List<int>();
            int storedFlags = include.StoredValues.Length;
            for (int i = 0; i < storedFlags; i++) {
                var value = include.StoredValues[i];
                if (value.IsError) { array = ArrayError(value.ErrorCode!); return true; }
                if (!value.HasValue) continue;
                if (!value.Number.HasValue) return false;
                if (value.Number.Value == 0) continue;
                selected.Add(i);
                if (i == storedFlags - 1)
                    for (int later = storedFlags; later < include.Length; later++) selected.Add(later);
            }
            if (selected.Count == 0) {
                if (args.Count == 2) { array = ArrayError("#CALC!"); return true; }
                if (!TryResolveFormulaArgument(args[2], out FormulaArgumentValue empty) || empty.IsUnresolvedFormula) return false;
                array = new FormulaArrayValue(1, 1, new[] { empty.HasValue ? empty : new FormulaArgumentValue(0, null) });
                return true;
            }
            array = SelectArrayVectors(input, selected, !byRows);
            return true;
        }

        private bool TryEvaluateArraySort(IReadOnlyList<string> args, FormulaArrayValue input, out FormulaArrayValue array) {
            array = null!;
            if (args.Count > 4 || !TryArrayNumber(args, 1, 1, out double index)
                || !TryArrayNumber(args, 2, 1, out double order)
                || !TryArrayFlag(args, 3, out bool byColumns)) return false;
            if (_formulaEvaluationDepthFrames?.Count > 0
                && _formulaEvaluationDepthFrames.Peek().UsedUnevaluatedFormulaCache) return false;
            int keyCount = byColumns ? input.Rows : input.Columns;
            index = Math.Truncate(index);
            if (index < 1 || index > keyCount || (order != 1 && order != -1)) {
                array = ArrayError("#VALUE!"); return true;
            }
            int vectors = byColumns ? input.Columns : input.Rows;
            int key = (int)index - 1;
            var keyKinds = new ArraySortKeyKind[vectors];
            for (int i = 0; i < vectors; i++) {
                var value = byColumns ? input.At(key, i) : input.At(i, key);
                if (!TryGetArraySortKeyKind(value, out keyKinds[i])) return false;
            }
            var selected = Enumerable.Range(0, vectors).ToArray();
            System.Array.Sort(selected, (left, right) => {
                ArraySortKeyKind leftKind = keyKinds[left], rightKind = keyKinds[right];
                int comparison;
                if (leftKind == ArraySortKeyKind.Blank || rightKind == ArraySortKeyKind.Blank) {
                    // Excel keeps blank keys last in both sort directions.
                    comparison = leftKind == rightKind ? 0 : leftKind == ArraySortKeyKind.Blank ? 1 : -1;
                } else {
                    comparison = ((int)leftKind).CompareTo((int)rightKind);
                    if (comparison == 0) {
                        FormulaArgumentValue leftValue = byColumns ? input.At(key, left) : input.At(left, key);
                        FormulaArgumentValue rightValue = byColumns ? input.At(key, right) : input.At(right, key);
                        comparison = leftKind == ArraySortKeyKind.Text
                            ? CompareSortText(leftValue.Text!, rightValue.Text!, out _)
                            : leftValue.Number!.Value.CompareTo(rightValue.Number!.Value);
                    }
                    comparison = Math.Sign(comparison) * (int)order;
                }
                return comparison == 0 ? left.CompareTo(right) : comparison;
            });
            for (int i = 1; i < vectors; i++) {
                int left = selected[i - 1], right = selected[i];
                if (keyKinds[left] != ArraySortKeyKind.Text || keyKinds[right] != ArraySortKeyKind.Text) continue;
                CompareSortText((byColumns ? input.At(key, left) : input.At(left, key)).Text!,
                    (byColumns ? input.At(key, right) : input.At(right, key)).Text!, out bool settled);
                if (!settled) return false;
            }
            array = SelectArrayVectors(input, selected, byColumns);
            return true;
        }

        private enum ArraySortKeyKind : byte { Number, Text, Boolean, Blank }

        private static bool TryGetArraySortKeyKind(FormulaArgumentValue value, out ArraySortKeyKind kind) {
            kind = default;
            if (value.IsError || value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) return false;
            if (!value.HasValue) { kind = ArraySortKeyKind.Blank; return true; }
            if (value.IsBoolean) { kind = ArraySortKeyKind.Boolean; return value.Number.HasValue; }
            if (value.Number.HasValue) {
                if (double.IsNaN(value.Number.Value) || double.IsInfinity(value.Number.Value)) return false;
                kind = ArraySortKeyKind.Number;
                return true;
            }
            if (value.Text == null || value.Text.Length == 0) return false;
            bool ordered = false;
            foreach (char character in value.Text) {
                if (IsIgnoredWhenSorting(character)) continue;
                if (GetTextWeight(character) < 0) return false;
                ordered = true;
            }
            kind = ArraySortKeyKind.Text;
            return ordered;
        }

        // Excel documents that sorting passes over these, and that text differing only by a hyphen puts the hyphen last.
        private static bool IsIgnoredWhenSorting(char character) => character is '-' or '\'';

        /// <summary>
        /// Orders two text keys in Excel's documented sort order, without regard to case. The order is always complete,
        /// but <paramref name="settled"/> is false for a pair whose real order depends on the language or isn't
        /// documented: a digit against punctuation, or text that differs only in where hyphens and apostrophes are.
        /// Such a pair in a list always leaves an unsettled pair next to each other once the list is sorted, so
        /// checking neighbours is enough.
        /// </summary>
        private static int CompareSortText(string left, string right, out bool settled) {
            settled = true;
            int leftIndex = 0, rightIndex = 0;
            while (true) {
                while (leftIndex < left.Length && IsIgnoredWhenSorting(left[leftIndex])) leftIndex++;
                while (rightIndex < right.Length && IsIgnoredWhenSorting(right[rightIndex])) rightIndex++;
                bool leftEnds = leftIndex == left.Length, rightEnds = rightIndex == right.Length;
                if (leftEnds || rightEnds) {
                    if (leftEnds != rightEnds) return leftEnds ? -1 : 1;
                    break;
                }
                int first = GetTextWeight(left[leftIndex++]), second = GetTextWeight(right[rightIndex++]);
                if (first == second) continue;
                settled = !(first < 10 && second is >= 20 and < 100 || second < 10 && first is >= 20 and < 100);
                return first.CompareTo(second);
            }

            if (string.Equals(left, right, StringComparison.OrdinalIgnoreCase)) return 0;
            bool leftPlain = left.IndexOf('-') < 0 && left.IndexOf('\'') < 0, rightPlain = right.IndexOf('-') < 0 && right.IndexOf('\'') < 0;
            settled = leftPlain && right.IndexOf('\'') < 0 || rightPlain && left.IndexOf('\'') < 0;
            return leftPlain != rightPlain ? leftPlain ? -1 : 1 : string.Compare(left, right, StringComparison.OrdinalIgnoreCase);
        }

        private bool TryArrayFlag(IReadOnlyList<string> args, int index, out bool flag) {
            flag = false;
            if (!TryArrayNumber(args, index, 0, out double number)) return false;
            flag = number != 0;
            return true;
        }

        private bool TryEvaluateArrayUnique(IReadOnlyList<string> args, FormulaArrayValue input, out FormulaArrayValue array) {
            array = null!;
            if (args.Count > 3 || !TryArrayFlag(args, 1, out bool byColumns)
                || !TryArrayFlag(args, 2, out bool exactlyOnce)) return false;
            int vectors = byColumns ? input.Columns : input.Rows;
            var comparer = new ArrayVectorComparer(input, byColumns);
            var counts = new Dictionary<int, int>(comparer);
            for (int i = 0; i < vectors; i++) {
                counts.TryGetValue(i, out int count);
                counts[i] = count + 1;
            }
            var selected = new List<int>();
            var seen = new HashSet<int>(comparer);
            for (int i = 0; i < vectors; i++)
                if (seen.Add(i) && (!exactlyOnce || counts[i] == 1)) selected.Add(i);
            if (selected.Count == 0) { array = ArrayError("#CALC!"); return true; }
            array = SelectArrayVectors(input, selected, byColumns);
            return true;
        }

        private static FormulaArrayValue SelectArrayVectors(FormulaArrayValue input, IReadOnlyList<int> selected, bool byColumns) {
            int rows = byColumns ? input.Rows : selected.Count;
            int columns = byColumns ? selected.Count : input.Columns;
            var values = new FormulaArgumentValue[rows * columns];
            for (int r = 0; r < rows; r++)
                for (int c = 0; c < columns; c++)
                    values[r * columns + c] = NormalizeArrayOutput(input.At(byColumns ? r : selected[r], byColumns ? selected[c] : c));
            return new FormulaArrayValue(rows, columns, values);
        }

        private sealed class ArrayVectorComparer : IEqualityComparer<int> {
            private readonly FormulaArrayValue _input;
            private readonly bool _byColumns;
            internal ArrayVectorComparer(FormulaArrayValue input, bool byColumns) { _input = input; _byColumns = byColumns; }
            private FormulaArgumentValue Value(int vector, int offset) =>
                NormalizeArrayOutput(_byColumns ? _input.At(offset, vector) : _input.At(vector, offset));
            private int Length => _byColumns ? _input.Rows : _input.Columns;
            public bool Equals(int left, int right) {
                for (int i = 0; i < Length; i++) {
                    var a = Value(left, i);
                    var b = Value(right, i);
                    if (a.IsBoolean != b.IsBoolean || a.IsError != b.IsError || a.Number != b.Number
                        || (!a.Number.HasValue && !string.Equals(a.Text, b.Text, StringComparison.OrdinalIgnoreCase))) return false;
                }
                return true;
            }
            public int GetHashCode(int vector) {
                unchecked {
                    int hash = 17;
                    for (int i = 0; i < Length; i++) {
                        var value = Value(vector, i);
                        hash = hash * 31 + (value.Number?.GetHashCode() ?? StringComparer.OrdinalIgnoreCase.GetHashCode(value.Text ?? ""));
                        hash = hash * 31 + (value.IsBoolean ? 1 : value.IsError ? 2 : 0);
                    }
                    return hash;
                }
            }
        }

        private static FormulaArgumentValue NormalizeArrayOutput(FormulaArgumentValue value) =>
            value.HasValue ? value : new FormulaArgumentValue(0, null);
    }
}
