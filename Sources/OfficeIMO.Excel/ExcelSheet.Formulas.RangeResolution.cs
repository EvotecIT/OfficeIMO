namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryResolveFormulaRangeReferenceWithError(string token, out ExcelSheet sheet,
            out int r1, out int c1, out int r2, out int c2, out FormulaArgumentValue error, bool allowOperators = true) {
            FormulaArgumentValue previousError = _formulaReferenceError;
            _formulaReferenceError = default;
            error = default;
            try {
                bool resolved = TryResolveFormulaRangeReference(token, out sheet, out r1, out c1, out r2, out c2, allowOperators);
                error = _formulaReferenceError;
                return resolved;
            } finally {
                _formulaReferenceError = previousError.IsError ? previousError : error;
            }
        }

        private bool TryResolveFormulaRange(string token, out IReadOnlyList<FormulaArgumentValue> values) {
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            return TryResolveFormulaRange(token, out values, ref remainingCellBudget);
        }

        private bool TryResolveFormulaRange(string token, out IReadOnlyList<FormulaArgumentValue> values, ref int remainingCellBudget) {
            return TryResolveFormulaRange(token, out values, ref remainingCellBudget, out _);
        }

        /// <summary>
        /// Resolves a reference, array constant or named array to its values. A range already resolved in this pass is
        /// returned as the same read-only array, so an aggregate over a shared column neither reads nor copies it again.
        /// </summary>
        private bool TryResolveFormulaRange(string token, out IReadOnlyList<FormulaArgumentValue> values,
            ref int remainingCellBudget, out bool isReference, bool coerceResultScalars = false) {
            values = Array.Empty<FormulaArgumentValue>();
            isReference = false;
            if (_formulaLexicalScope != null && TryGetLexicalValue(token, out FormulaLexicalValue lexical)
                && !lexical.Reference.HasValue) {
                if (lexical.Array == null) return false;
                isReference = true;
                if (lexical.Array.StoredValues.Length > remainingCellBudget) return false;
                remainingCellBudget -= lexical.Array.StoredValues.Length;
                values = GetArrayRangeArguments(lexical.Array, coerceResultScalars);
                return true;
            }
            bool resolved = TryResolveFormulaRangeReferenceWithError(token, out ExcelSheet sheet,
                out int r1, out int c1, out int r2, out int c2, out FormulaArgumentValue referenceError);
            if (!resolved) {
                // A qualified OFFSET failure belongs to this expression. Keep
                // resolving the other inputs before publishing its typed error.
                if (referenceError.IsError) { isReference = true; return true; }
                string expression = token.Trim();
                if (t_formulaArrayMode == FormulaArrayMode.Ordinary && TrySelectRangeBranch(expression, out string branch))
                    return TryResolveFormulaRange(branch, out values, ref remainingCellBudget, out isReference, coerceResultScalars);
                if (expression.StartsWith("{", StringComparison.Ordinal) || IsSupportedArrayCall(expression) || YieldsArray(expression)) {
                    isReference = true;
                    if (!TryEvaluateArrayValue(expression, 0, out FormulaArrayValue array)
                        || array.StoredValues.Length > remainingCellBudget) return false;
                    remainingCellBudget -= array.StoredValues.Length;
                    values = GetArrayRangeArguments(array, coerceResultScalars);
                    return true;
                }
                if (expression.IndexOf('(') >= 0
                    && !ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(expression, out _)
                    && TryGetLambdaInvocation(expression, out FormulaLambda lambda, out string arguments)) {
                    isReference = true;
                    if (!TryEvaluateLambdaArrayResult(lambda, arguments, 0, out FormulaArrayValue array)
                        || array.StoredValues.Length > remainingCellBudget) return false;
                    remainingCellBudget -= array.StoredValues.Length;
                    values = GetArrayRangeArguments(array, coerceResultScalars);
                    return true;
                }
                if (TryResolveDefinedNameArray(expression, 0, out FormulaArrayValue namedArray)) {
                    isReference = true;
                    if (namedArray.StoredValues.Length > remainingCellBudget) return false;
                    remainingCellBudget -= namedArray.StoredValues.Length;
                    values = GetArrayRangeArguments(namedArray, coerceResultScalars);
                    return true;
                }
                return false;
            }
            isReference = true;
            return TryReadFormulaRangeValues(sheet, r1, c1, r2, c2, out values, ref remainingCellBudget);
        }

        private bool TryReadFormulaRangeValues(ExcelSheet sheet, int r1, int c1, int r2, int c2,
            out IReadOnlyList<FormulaArgumentValue> values, ref int remainingCellBudget) {
            values = Array.Empty<FormulaArgumentValue>();
            int rows = r2 - r1 + 1, columns = c2 - c1 + 1;
            if (rows <= 0 || columns <= 0 || (long)rows * columns > int.MaxValue) return false;
            NoteLinkedRead(sheet);
            r2 = GetStoredRangeBottom(sheet, r1, c1, r2, c2);
            if (!TryGetFormulaRangeCellCount(r1, c1, r2, c2, out int cellCount) || cellCount > remainingCellBudget) {
                return false;
            }

            remainingCellBudget -= cellCount;
            if (TryReuseCalculatedRange(sheet, r1, c1, r2, c2, out FormulaArgumentValue[] reused)) {
                values = CreateRangeValues(reused, rows, columns);
                return true;
            }
            var cells = new FormulaArgumentValue[cellCount];
            FormulaEvaluationDepthFrame? frame = BeginCalculatedRange();
            bool complete = false;
            try {
                int index = 0;
                for (int row = r1; row <= r2; row++) {
                    for (int column = c1; column <= c2; column++) {
                        cells[index++] = ResolveFormulaDependency(sheet, row, column);
                    }
                }
                complete = true;
            } finally {
                if (frame != null) EndCalculatedRange(frame, complete, sheet, r1, c1, r2, c2, cells);
            }

            values = CreateRangeValues(cells, rows, columns);
            return true;
        }

        /// <summary>
        /// Returns a range already resolved in this pass. Its cells cannot change within a pass, so aggregates over a
        /// shared column read it once; the dependency depth it recorded is charged as resolving each cell would.
        /// </summary>
        private bool TryReuseCalculatedRange(ExcelSheet sheet, int r1, int c1, int r2, int c2, out FormulaArgumentValue[] values) {
            values = null!;
            if (_formulaCalculationContext is not { IsDisposed: false } context
                || _formulaEvaluationStack == null
                || _formulaEvaluationDepthFrames is not { Count: > 0 } frames
                || !context.Ranges.TryGetValue((sheet.FormulaSheetKey, r1, c1, r2, c2), out var range)
                || _formulaEvaluationStack.Count + range.Depth > _excelDocument.Calculation.MaxDependencyDepth) return false;
            frames.Peek().IncludeChild(range.Depth);
            values = range.Values;
            return true;
        }

        /// <summary>Collects the range's dependency outcome in a frame of its own, so it can be kept and later charged again.</summary>
        private FormulaEvaluationDepthFrame? BeginCalculatedRange() {
            if (_formulaCalculationContext is not { IsDisposed: false }
                || _formulaEvaluationCache == null
                || _formulaEvaluationDepthFrames is not { Count: > 0 } frames
                || frames.Peek().DependencyGuardBlocked) return null;
            var frame = new FormulaEvaluationDepthFrame();
            frames.Push(frame);
            return frame;
        }

        private void EndCalculatedRange(FormulaEvaluationDepthFrame frame, bool complete, ExcelSheet sheet,
            int r1, int c1, int r2, int c2, FormulaArgumentValue[] values) {
            _formulaEvaluationDepthFrames!.Pop();
            FormulaEvaluationDepthFrame parent = _formulaEvaluationDepthFrames.Peek();
            parent.IncludeChild(frame.MaximumChildDepth);
            if (frame.DependencyGuardBlocked) parent.BlockByDependencyGuard();
            if (frame.UsedUnevaluatedFormulaCache) parent.MarkUnevaluatedFormulaCache();
            if (complete && !frame.DependencyGuardBlocked && !frame.UsedUnevaluatedFormulaCache
                && _formulaCalculationContext is { IsDisposed: false } context
                && !Array.Exists(values, static value => value.IsUnresolvedFormula)) {
                context.RememberRange((sheet.FormulaSheetKey, r1, c1, r2, c2), values, frame.MaximumChildDepth);
            }
        }

        private IReadOnlyList<FormulaArgumentValue> GetArrayRangeArguments(FormulaArrayValue array, bool coerceResultScalars) {
            if (array.IsScalarArgument) return coerceResultScalars
                ? new[] { CoerceScalarAggregateArgument(array.First) } : array.StoredValues;
            // Array elements keep their type, but numeric aggregates leave out logicals and text as they do in references.
            FormulaArgumentValue[] values = array.StoredValues;
            for (int index = 0; index < values.Length; index++) {
                FormulaArgumentValue value = values[index];
                if (value.SourceCellKind != null && !(value.IsBoolean && value.SourceCellKind != ExcelCellDataKind.Boolean)
                    || !value.IsBoolean && (value.Number.HasValue || !value.HasValue || value.IsError || value.IsUnresolvedFormula)) continue;
                if (ReferenceEquals(values, array.StoredValues)) values = (FormulaArgumentValue[])array.StoredValues.Clone();
                values[index] = value.AsReferencedValue();
            }
            return CreateRangeValues(values, array.Rows, array.Columns);
        }

        private static bool TryGetFormulaArrayCellCount(int r1, int c1, int r2, int c2, out int cellCount) =>
            TryGetFormulaRangeCellCount(r1, c1, r2, c2, out cellCount) && cellCount <= MaxFormulaArrayCells;

        private static bool TryGetFormulaRangeCellCount(int r1, int c1, int r2, int c2, out int cellCount) {
            cellCount = 0;
            long rowCount = (long)r2 - r1 + 1;
            long columnCount = (long)c2 - c1 + 1;
            long totalCells = rowCount * columnCount;
            if (rowCount <= 0 || columnCount <= 0 || totalCells > MaxResolvedFormulaRangeCells) {
                return false;
            }

            cellCount = (int)totalCells;
            return true;
        }

    }
}
