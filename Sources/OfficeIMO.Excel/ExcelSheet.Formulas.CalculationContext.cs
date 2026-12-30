namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // One context per workbook calculation, or per standalone sheet calculation.
        // Referenced sheets already borrow these objects when resolving dependencies.
        internal sealed class FormulaCalculationContext : IDisposable {
            internal FormulaCalculationContext(bool workbookPass = false) => IsWorkbookPass = workbookPass;

            internal bool IsWorkbookPass { get; }

            /// <summary>Whether a result of the pass used the stored value of a formula that was not calculated and may be out of date.</summary>
            internal bool HasStaleResults { get; set; }

            internal FormulaEvaluationResults Cache { get; } = new();
            internal HashSet<long> Stack { get; } = new();
            internal Stack<FormulaEvaluationDepthFrame> DepthFrames { get; } = new();
            internal FormulaEvaluationGuardState GuardState { get; } = new();
            internal Dictionary<string, ExcelSheet> ReferenceSheets { get; } = new(StringComparer.OrdinalIgnoreCase);
            /// <summary>Parsed qualified or absolute references by text; the text alone determines each entry.</summary>
            internal Dictionary<string, FormulaReferenceSyntax> ReferenceSyntax { get; } = new(StringComparer.Ordinal);
            /// <summary>Resolved ranges whose every cell held its final value for the pass, with the deepest dependency among them.</summary>
            internal Dictionary<(object Part, int R1, int C1, int R2, int C2), (FormulaArgumentValue[] Values, int Depth)> Ranges { get; } = new();
            /// <summary>Lookup ranges that hold formulas or array output, which lookups keep reading cell by cell.</summary>
            internal HashSet<(object Part, int R1, int C1, int R2, int C2)> LazyRanges { get; } = new();
            /// <summary>The rows below the header of each active filter, by sheet, read when a subtotal meets a hidden row.</summary>
            internal Dictionary<Uri, List<(int First, int Last)>> FilteredRows { get; } = new();
            /// <summary>Aggregate folds of whole ranges whose every cell held its final value, with their deepest dependency.</summary>
            internal Dictionary<(object Part, int R1, int C1, int R2, int C2), (FormulaRangeFold Fold, int Depth)> RangeFolds { get; } = new();
            /// <summary>Folds of a kept column of plain values from one start row, after every 256 rows.</summary>
            internal Dictionary<(FormulaArgumentValue[] Column, int FirstRow), List<FormulaRangeFold>> ColumnFolds { get; } = new();
            private const int MaximumColumnFolds = 256 * 1024;
            private int _columnFolds;

            internal bool ReserveColumnFold() => _columnFolds < MaximumColumnFolds && ++_columnFolds > 0;

            private const int MaximumRememberedCells = 8 * 1024 * 1024;
            private int _rememberedCells;

            /// <summary>Keeps a resolved range for the pass while all kept ranges stay within a fixed amount of memory.</summary>
            internal bool RememberRange((object Part, int R1, int C1, int R2, int C2) key, FormulaArgumentValue[] values, int depth) {
                if (values.Length > MaximumRememberedCells - _rememberedCells) return false;
                _rememberedCells += values.Length;
                Ranges[key] = (values, depth);
                _searches[values] = new FormulaValueIndex(values);
                return true;
            }

            /// <summary>Forgets the kept ranges after an iteration changed the values they were read from.</summary>
            internal void ForgetRanges() {
                Ranges.Clear();
                _searches.Clear();
                _lineSearches.Clear();
                _rememberedCells = 0;
                RangeFolds.Clear();
                ColumnFolds.Clear();
                _columnFolds = 0;
            }

            // Arrays compare by identity, so only a kept range is found here.
            private readonly Dictionary<FormulaArgumentValue[], FormulaValueIndex> _searches = new();

            internal bool IsKept(FormulaArgumentValue[] values) => _searches.ContainsKey(values);

            /// <summary>The index of a kept range, whose values are final for the pass and hold no unresolved formula.</summary>
            internal bool TryGetValueIndex(FormulaArgumentValue[] values, out FormulaValueIndex index) =>
                _searches.TryGetValue(values, out index!);

            // The same for one row or column of a kept range.
            private readonly Dictionary<(FormulaArgumentValue[] Values, int Offset, int Stride, int Count), FormulaValueIndex> _lineSearches = new();

            internal bool TryGetValueIndex(FormulaArgumentValue[] values, int offset, int stride, int count, out FormulaValueIndex index) {
                if (!_searches.TryGetValue(values, out index!)) return false;
                if (offset == 0 && stride == 1 && count == values.Length) return true;
                var key = (values, offset, stride, count);
                if (!_lineSearches.TryGetValue(key, out index!)) _lineSearches.Add(key, index = new FormulaValueIndex(values, offset, stride, count));
                return true;
            }

            private SharedStringCache? _sharedStrings;
            private long _sharedStringMutationVersion;
            private FormulaDefinedNameResolutionCatalog? _definedNames;
            private long _definedNameMutationVersion;
            internal bool? UsesUnicodeTextPositions { get; set; }
            internal bool CircularGroupCandidate { get; set; }
            internal bool CircularGroupsAttempted { get; set; }
            internal HashSet<long>? CircularSweepInputs { get; set; }
            internal Dictionary<long, (FormulaArgumentValue Value, int Depth)?>? IterationPreview { get; set; }

            private FormulaIterationOptions? _iterationOptions;
            private bool _readIterationOptions;
            private ExcelFormulaDependencyGraph? _iterationGraph;
            private DateTime? _localCalculationTime;
            internal bool IsDisposed { get; private set; }
            internal DateTime LocalCalculationTime => _localCalculationTime ??= DateTime.Now;

            internal void RememberPreviewCacheEntry(long key) {
                if (IterationPreview == null || IterationPreview.ContainsKey(key)) return;
                IterationPreview.Add(key, Cache.TryGetValue(key, out var value) ? value : null);
            }

            internal FormulaIterationOptions? GetIterationOptions(ExcelDocument document) {
                if (!_readIterationOptions) {
                    _iterationOptions = ReadIterationOptions(document);
                    _readIterationOptions = true;
                }
                return _iterationOptions;
            }

            internal ExcelFormulaDependencyGraph GetIterationDependencyGraph(ExcelDocument document) =>
                _iterationGraph ??= document.InspectFormulas(evaluateSupport: false).DependencyGraph;

            /// <summary>
            /// Sizes the per-cell cache for the formulas a sheet is about to evaluate. Growing it one doubling at a
            /// time copies it several times over, and for a few thousand formulas every copy is a large object.
            /// </summary>
            internal void ReserveFormulaCells(string sheetName, int formulaCells) {
#if NET8_0_OR_GREATER
                if (formulaCells <= 0) return;
                Cache.EnsureCapacity(Cache.Count + formulaCells);
#endif
            }

            // Cross-sheet wrappers borrow this snapshot only while the pass owns it.
            internal SharedStringCache GetSharedStrings(Func<SharedStringCache> build, long mutationVersion) {
                if (_sharedStrings == null || _sharedStringMutationVersion != mutationVersion) {
                    _sharedStrings?.Dispose();
                    _sharedStrings = build();
                    _sharedStringMutationVersion = mutationVersion;
                }
                return _sharedStrings;
            }

            public void Dispose() {
                _sharedStrings?.Dispose();
                _sharedStrings = null;
                _definedNames = null;
                IsDisposed = true;
            }

            internal FormulaDefinedNameResolutionCatalog GetDefinedNames(ExcelSheet owner, long mutationVersion) {
                if (_definedNames == null || _definedNameMutationVersion != mutationVersion) {
                    _definedNames = new FormulaDefinedNameResolutionCatalog(owner);
                    _definedNameMutationVersion = mutationVersion;
                }
                return _definedNames;
            }
        }

        private FormulaCalculationContext? _formulaCalculationContext;

        // Each expression owns reference failures. A nested expression returns its
        // typed error to IFERROR/ISERROR rather than leaking it into the parent scope.
        private FormulaArgumentValue _formulaReferenceError;

        private bool TryEvaluateFormulaValue(string formula, out FormulaArgumentValue result, bool allowScalarExpression = true) {
            result = default;
            if (!HasSufficientFormulaExecutionStack() || _scalarFormulaEvaluationDepth >= 128) return false;
            _scalarFormulaEvaluationDepth++;
            FormulaArgumentValue previousError = _formulaReferenceError;
            _formulaReferenceError = default;
            try {
                bool evaluated;
                if (allowScalarExpression) {
                    if (string.IsNullOrWhiteSpace(formula) || formula.Length > MaxSupportedFormulaLength) return false;
                    evaluated = TryEvaluateScalarExpression(NormalizeSupportedFunctionPrefix(formula), out result);
                } else {
                    evaluated = TryEvaluateFormulaValueCore(formula, out result);
                    if (!evaluated && ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? call)) {
                        _formulaReferenceError = default;
                        evaluated = TryEvaluateIntersectedCall(call!, out result) || TryEvaluateCoercedCall(call!, out result);
                    }
                }
                // A reference error is a result only after the owning expression
                // qualifies every required input. It must never turn an unsupported
                // expression into an error that IFERROR can silently replace.
                if (evaluated && _formulaReferenceError.IsError) { result = _formulaReferenceError; return true; }
                if (evaluated && !TryNormalizeFormulaResult(ref result)) return false;
                return evaluated;
            } finally {
                _formulaReferenceError = previousError;
                _scalarFormulaEvaluationDepth--;
            }
        }

        private static bool TryNormalizeFormulaResult(ref FormulaArgumentValue result) {
            if (result.Number.HasValue && (double.IsNaN(result.Number.Value) || double.IsInfinity(result.Number.Value)))
                result = FormulaArgumentValue.Error("#NUM!");
            // A number's own spelling is digits, signs and letters only.
            return result.IsTextNumberSpelling || result.Text == null || result.PreservesTextCodeUnits || HasWellFormedFormulaText(result.Text);
        }

        // Legacy text indexing counts UTF-16 units. A slice through a surrogate pair
        // is not a supported calculated text result; leave that shape to the spreadsheet host.
        // The text cache encodes control and other XML-illegal characters as SpreadsheetML XStrings.
        private static bool HasWellFormedFormulaText(string text) {
#if NET8_0_OR_GREATER
            if (text.AsSpan().IndexOfAnyInRange('\uD800', '\uDFFF') < 0) return true;
#endif
            for (int index = 0; index < text.Length; index++) {
                char character = text[index];
                if (char.IsHighSurrogate(character)) {
                    if (++index == text.Length || !char.IsLowSurrogate(text[index])) return false;
                } else if (char.IsLowSurrogate(character)) {
                    return false;
                }
            }
            return true;
        }

    }
}
