using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int MaxSupportedFormulaLength = 8192;
        private FormulaEvaluationResults? _formulaEvaluationCache;
        private HashSet<long>? _formulaEvaluationStack;
        private Stack<FormulaEvaluationDepthFrame>? _formulaEvaluationDepthFrames;
        private FormulaEvaluationGuardState? _formulaEvaluationGuardState;
        private IReadOnlyDictionary<uint, SharedFormulaDefinition>? _formulaEvaluationSharedDefinitions;
        private Dictionary<string, IReadOnlyDictionary<uint, SharedFormulaDefinition>>? _formulaEvaluationSharedDefinitionsBySheet;
        private string? _formulaEvaluationCellReference;
        // The cell a formula shape's relative references resolve against; zero while the evaluated text is A1 text.
        private int _formulaShapeRow;
        private int _formulaShapeColumn;

        internal sealed partial class FormulaEvaluationGuardState {
            internal bool DependencyGuardBlocked { get; set; }
            internal int LambdaDepth { get; set; }
            internal int LambdaArgumentsDepth { get; set; }
            internal int RemainingLambdaInvocations { get; set; }
            internal HashSet<string> ActiveDefinedNames { get; } = new(StringComparer.OrdinalIgnoreCase);
        }

        internal sealed class FormulaEvaluationDepthFrame {
            private const int MaximumPooledFrames = 64;
            [ThreadStatic]
            private static Stack<FormulaEvaluationDepthFrame>? t_pool;

            /// <summary>Returns a cleared frame; a calculation pass needs one per formula cell it evaluates.</summary>
            internal static FormulaEvaluationDepthFrame Rent() {
                Stack<FormulaEvaluationDepthFrame>? pool = t_pool;
                if (pool == null || pool.Count == 0) return new FormulaEvaluationDepthFrame();
                FormulaEvaluationDepthFrame frame = pool.Pop();
                frame.MaximumChildDepth = 0;
                frame.DependencyGuardBlocked = false;
                frame.UsedUnevaluatedFormulaCache = false;
                frame.LinkedReads = 0;
                return frame;
            }

            /// <summary>Takes back a frame that is off the evaluation stack and no longer read.</summary>
            internal static void Return(FormulaEvaluationDepthFrame frame) {
                Stack<FormulaEvaluationDepthFrame> pool = t_pool ??= new Stack<FormulaEvaluationDepthFrame>();
                if (pool.Count < MaximumPooledFrames) pool.Push(frame);
            }

            internal int MaximumChildDepth { get; private set; }
            internal bool DependencyGuardBlocked { get; private set; }
            internal bool UsedUnevaluatedFormulaCache { get; private set; }
            /// <summary>How often the formula itself read values stored with a link, not through other cells.</summary>
            internal int LinkedReads { get; set; }
            internal DirectFormulaIteration? DirectIteration { get; set; }

            internal void IncludeChild(int depth) {
                if (depth > MaximumChildDepth) {
                    MaximumChildDepth = depth;
                }
            }

            /// <summary>Returns the recorded depth and starts measuring again, to learn the depth of the next cells alone.</summary>
            internal int TakeChildDepth() {
                int depth = MaximumChildDepth;
                MaximumChildDepth = 0;
                return depth;
            }

            internal void BlockByDependencyGuard() {
                DependencyGuardBlocked = true;
            }

            internal void MarkUnevaluatedFormulaCache() {
                UsedUnevaluatedFormulaCache = true;
            }
        }

        /// <summary>
        /// Evaluates supported formulas on this sheet and writes cached results.
        /// </summary>
        public int Calculate() {
            using var context = new FormulaCalculationContext();
            int count = Calculate(context);
            if (context.HasStaleResults) _excelDocument.UpdateStaleResultRequest(hasStaleResults: true, wholeWorkbook: false);
            if (count > 0) WriteLock(_excelDocument.RefreshStoredChartValues);
            return count;
        }

        private int _formulaCellCountHint;

        internal int Calculate(FormulaCalculationContext context) {
            MaterializePendingDirectCellValues();

            int count = 0;
            WriteLock(() => {
                MaterializePendingDirectCellValues();
                // Formulas reach other sheets too, whose buffered cells must be in their worksheets by then.
                MaterializeDirectDataSetImportIfNeeded();
                // The write lock makes this thread the workbook's only evaluator, so the pass may reuse parsed syntax.
                using ExcelFormulaSyntaxCache.Scope syntaxScope = _excelDocument.FormulaSyntaxCache.Enter();
                long formulaInputMutationVersion = _excelDocument.CaptureFormulaInputMutationVersion();

                var previousCache = _formulaEvaluationCache;
                var previousCalculationContext = _formulaCalculationContext;
                var previousStack = _formulaEvaluationStack;
                var previousDepthFrames = _formulaEvaluationDepthFrames;
                var previousGuardState = _formulaEvaluationGuardState;
                var previousSharedDefinitions = _formulaEvaluationSharedDefinitions;
                var previousSharedDefinitionsBySheet = _formulaEvaluationSharedDefinitionsBySheet;
                _formulaEvaluationCache = context.Cache;
                _formulaCalculationContext = context;
                _formulaEvaluationStack = context.Stack;
                _formulaEvaluationDepthFrames = context.DepthFrames;
                _formulaEvaluationGuardState = context.GuardState;
                bool changed = false;
                bool allFormulasEvaluated = true;
                bool passCompleted = false;
                _calculatedVolatileFormulas = null;
                var recalculatedCells = new List<string>();

                try {
                    // One walk lists the formula cells for the pass, the shared-formula check and the array index.
                    // The previous pass's count sizes the list, so a sheet recalculated again copies no growing buffer.
                    // Inside the try, so a failure here still restores the sheet's calculation state.
                    var formulaCells = new List<ExcelFormulaCell>(_formulaCellCountHint);
                    foreach (ExcelFormulaCell formulaCell in EnumerateFormulaCells()) formulaCells.Add(formulaCell);
                    _formulaCellCountHint = formulaCells.Count;
                    GetFixedArraySheetIndex(formulaCells);
                    _formulaEvaluationSharedDefinitions = HasSharedFormulas(formulaCells)
                        ? BuildSharedFormulaDefinitions()
                        : new Dictionary<uint, SharedFormulaDefinition>();
                    _formulaEvaluationSharedDefinitionsBySheet = new Dictionary<string, IReadOnlyDictionary<uint, SharedFormulaDefinition>>(
                        StringComparer.OrdinalIgnoreCase) {
                        [Name] = _formulaEvaluationSharedDefinitions
                    };
                    bool hasArrayMetadata = _excelDocument.HasCellMetadataPart;
                    if (hasArrayMetadata) PlanDynamicArrayOwners();
                    context.ReserveFormulaCells(Name, formulaCells.Count);
                    ReserveFormulaResultMarkup(formulaCells);
                    recalculatedCells.Capacity = formulaCells.Count;
                    foreach (var cell in formulaCells) {
                        if (hasArrayMetadata && (!cell.HasFormula || IsNativeVolatileSpillCacheMarker(cell)
                            && cell.Record!.TryGetPosition(out int row, out int column)
                            && TryResolveFixedArrayChild(row, column, out FormulaArgumentValue spillChild)
                            && !spillChild.IsUnresolvedFormula)) continue;
                        _formulaEvaluationGuardState.DependencyGuardBlocked = false;
                        if (!TryEvaluateFormulaCellValue(cell, out FormulaArgumentValue result)
                            && !TryRecoverCircularFormulaCell(cell, out result)) {
                            allFormulasEvaluated = false;
                            if (_formulaEvaluationGuardState.DependencyGuardBlocked) {
                                // The last known value stays readable; the mark asks the next application to refresh it.
                                if (cell.CalculateCell != true) {
                                    cell.SetCalculateCell(true);
                                    changed = true;
                                }
                            }

                            continue;
                        }

                        if (TryGetDynamicArrayPlan(cell, out DynamicArrayPlan dynamicPlan)) {
                            WriteDynamicArrayFormulaCache(dynamicPlan);
                        } else {
                            SetFormulaCachedValue(cell, result);
                            if (TryGetCalculatedArray(cell, out FormulaArrayValue array)) WriteFixedArrayFormulaCache(cell, array);
                        }
                        if (result.IsUnevaluatedFormulaCache && _excelDocument.HasFormulaMutationsSinceLoad) {
                            // The value follows a stored result that may be out of date, so the cell stays marked as such.
                            allFormulasEvaluated = false;
                            context.HasStaleResults = true;
                        } else {
                            MarkCalculated(cell, _formulaEvaluationSharedDefinitions);
                            recalculatedCells.Add(cell.Reference ?? string.Empty);
                        }
                        changed = true;
                        count++;
                    }
                    passCompleted = true;
                } finally {
                    // A sheet whose every formula was evaluated is marked as a whole below, which answers each of its
                    // cells as their own marks would; otherwise, or when the pass stops early, each cell keeps its mark.
                    if (!passCompleted || !allFormulasEvaluated) {
                        foreach (string reference in recalculatedCells) {
                            MarkFormulaCellRecalculated(reference, formulaInputMutationVersion);
                        }
                    }
                    _formulaEvaluationCache = previousCache;
                    _formulaCalculationContext = previousCalculationContext;
                    _formulaEvaluationStack = previousStack;
                    _formulaEvaluationDepthFrames = previousDepthFrames;
                    _formulaEvaluationGuardState = previousGuardState;
                    _formulaEvaluationSharedDefinitions = previousSharedDefinitions;
                    _formulaEvaluationSharedDefinitionsBySheet = previousSharedDefinitionsBySheet;
                }

                if (changed) {
                    _hasWorksheetMutations = true;
                    MarkRequiresSavePreparation();
                    ClearCellTextSharedStringCache();
                }

                if (allFormulasEvaluated) {
                    MarkFormulaSheetRecalculated(formulaInputMutationVersion);
                }

            });

            return count;
        }

        /// <summary>
        /// Leaves a formula with a current result without a calculate flag, as Excel does, except one that calls a volatile
        /// function: Excel marks those, so that an application calculates them again when it opens the workbook.
        /// </summary>
        private void MarkCalculated(ExcelFormulaCell cell, IReadOnlyDictionary<uint, SharedFormulaDefinition>? sharedDefinitions) {
            string? text = cell.FormulaText;
            if (string.IsNullOrEmpty(text) && cell.SharedIndex is uint shared && sharedDefinitions != null
                && sharedDefinitions.TryGetValue(shared, out SharedFormulaDefinition? definition)) {
                text = definition.Formula;
            }
            bool isVolatile = text != null && ExcelDocument.WorkbookIntelligenceFunctions.CallsVolatile(text);
            if (isVolatile && cell.Reference is string reference) {
                (_calculatedVolatileFormulas ??= new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase))[reference] = cell.FormulaText;
            }
            // The cell leaves an equal flag as it is.
            cell.Record!.SetCalculateCell(isVolatile ? true : null);
        }

        // Volatile formulas whose flag stands beside a current result, by cell, with their stored text.
        private Dictionary<string, string?>? _calculatedVolatileFormulas;

        /// <summary>Whether the cell's calculate flag says that its result is out of date, not only that its formula is volatile.</summary>
        private bool IsMarkedStale(ExcelFormulaCell cell) =>
            cell.CalculateCell == true && !(cell.Reference is string reference && _calculatedVolatileFormulas != null
                && _calculatedVolatileFormulas.TryGetValue(reference, out string? text) && text == cell.FormulaText);

        /// <summary>
        /// Grows the grid's markup storage once for the cached results the pass is about to write into formula cells that
        /// have none, instead of doubling it as the values arrive.
        /// </summary>
        private void ReserveFormulaResultMarkup(List<ExcelFormulaCell> formulaCells) {
            int nodes = 0, attributes = 0;
            OfficeXmlTree? tree = null;
            foreach (ExcelFormulaCell cell in formulaCells) {
                if (cell.Record is not GridFormulaCellRecord grid) continue;
                tree ??= GetOrCreateSheetData().Root.Tree;
                if (tree == null) return;
                grid.CountCachedResultMarkup(tree, ref nodes, ref attributes);
            }
            if (nodes > 0 || attributes > 0) tree!.EnsureCapacity(nodes, attributes);
        }

        private bool TryEvaluateFormulaCell(ExcelFormulaCell cell, out double result) {
            result = 0;
            if (!TryEvaluateFormulaCellValue(cell, out FormulaArgumentValue value) || !value.Number.HasValue) {
                return false;
            }

            result = value.Number.Value;
            return true;
        }

        private bool TryEvaluateNestedFormulaCell(
            ExcelFormulaCell cell,
            out FormulaArgumentValue result,
            IReadOnlyDictionary<uint, SharedFormulaDefinition>? sharedFormulaDefinitions = null,
            ExcelSheet? dependencyCaller = null) {
            result = default;
            if (!cell.HasFormula) {
                return false;
            }
            // Imported formulas must not recalculate schema-owned literal column names.
            if (FormulaTargetsTableHeader(cell)) return false;

            string formula = ReduceDeletedReferences(ResolveCellFormulaText(
                cell,
                sharedFormulaDefinitions ?? _formulaEvaluationSharedDefinitions));

            string? reference = GetNormalizedReference(cell);
            string? previousCellReference = _formulaEvaluationCellReference;
            // Expression nesting belongs to a single formula. Dependency cells have
            // their own nesting budget and are bounded by MaxDependencyDepth.
            int previousScalarDepth = _scalarFormulaEvaluationDepth;
            FormulaLexicalScope? previousLexicalScope = _formulaLexicalScope;
            if (previousLexicalScope != null) _formulaLexicalScope = null;
            int previousShapeRow = _formulaShapeRow;
            int previousShapeColumn = _formulaShapeColumn;
            using var arrayMode = new FormulaArrayModeScope(cell.FormulaKind == ExcelFormulaKind.Array
                ? FormulaArrayMode.ArrayFormula : FormulaArrayMode.Ordinary);
            _formulaEvaluationCellReference = reference;
            _scalarFormulaEvaluationDepth = 0;
            _formulaShapeRow = _formulaShapeColumn = 0;
            try {
                if (reference == null
                    || _formulaEvaluationCache == null
                    || _formulaEvaluationStack == null
                    || _formulaEvaluationDepthFrames == null
                    || _formulaEvaluationGuardState == null) {
                    bool supported = cell.FormulaKind == ExcelFormulaKind.Array
                        ? TryEvaluateAuthoredFormulaCell(cell, formula, out result)
                        : TryEvaluateOrdinaryFormula(formula, out result);
                    if (supported) result = NormalizeLookupResult(result);
                    return supported;
                }

                long cacheKey = GetFormulaEvaluationCacheKey(cell, reference);
                if (_formulaEvaluationCache.TryGetValue(cacheKey, out (FormulaArgumentValue Value, int Depth) cached)) {
                    if (_formulaCalculationContext?.CircularSweepInputs is { } inputs && !inputs.Contains(cacheKey)
                        || _formulaEvaluationStack.Count + cached.Depth > _excelDocument.Calculation.MaxDependencyDepth) {
                        BlockCurrentFormulaByDependencyGuard();
                        return false;
                    }

                    if (_formulaEvaluationDepthFrames.Count > 0) {
                        _formulaEvaluationDepthFrames.Peek().IncludeChild(cached.Depth);
                        if (cached.Value.IsUnevaluatedFormulaCache)
                            _formulaEvaluationDepthFrames.Peek().MarkUnevaluatedFormulaCache();
                    }

                    result = cached.Value;
                    return true;
                }

                if (_formulaEvaluationStack.Count >= _excelDocument.Calculation.MaxDependencyDepth
                    || _formulaCalculationContext?.CircularSweepInputs != null
                    || _formulaCalculationContext?.IterationPreview != null && cell.FormulaKind == ExcelFormulaKind.Array) {
                    BlockCurrentFormulaByDependencyGuard();
                    return false;
                }

                if (_formulaEvaluationStack.Contains(cacheKey)) {
                    if (_formulaCalculationContext?.IterationPreview == null
                        && ReferenceEquals(dependencyCaller, this) && reference == previousCellReference) {
                        if (_formulaEvaluationDepthFrames.Count > 0
                            && TryGetDirectIterationValue(cell, reference, _formulaEvaluationDepthFrames.Peek(), out result))
                            return true;
                    }
                    if (_formulaCalculationContext is { IterationPreview: null }) {
                        _formulaCalculationContext.CircularGroupCandidate = true;
                    }
                    BlockCurrentFormulaByDependencyGuard();
                    return false;
                }

                if (TryGetFailedFormulaCell(cacheKey)) return false;
                FormulaEvaluationGuardState guard = _formulaEvaluationGuardState!;
                var pending = new PendingFormulaCell(this, cell, cacheKey, sharedFormulaDefinitions);
                if (guard.Suspended != null || guard.Nested.Count >= MaximumNestedFormulaCells && TrySuspendFormulaChain(pending)) {
                    BlockCurrentFormulaByDependencyGuard();
                    return false;
                }

                _formulaEvaluationStack.Add(cacheKey);
                guard.Nested.Add(pending);
                var depthFrame = FormulaEvaluationDepthFrame.Rent();
                _formulaEvaluationDepthFrames.Push(depthFrame);
                bool evaluated = false;
                int evaluationDepth = 0;
                try {
                    if (!(cell.FormulaKind == ExcelFormulaKind.Array
                        ? TryEvaluateAuthoredFormulaCell(cell, formula, out result)
                        : TryEvaluateOrdinaryFormula(GetFormulaShape(cell, formula, reference), out result))) {
                        return false;
                    }
                    if (depthFrame.DependencyGuardBlocked || guard.Suspended != null) {
                        return false;
                    }
                    if (depthFrame.DirectIteration is { } iteration) {
                        if (depthFrame.UsedUnevaluatedFormulaCache
                            || !TryMeasureIterationDependents(iteration, cacheKey, result, out double dependentChange)) return false;
                        while (iteration.Advance(result, dependentChange)) {
                            _formulaCalculationContext!.ForgetRanges();
                            if (!TryEvaluateOrdinaryFormula(GetFormulaShape(cell, formula, reference), out result)
                                || depthFrame.DependencyGuardBlocked || depthFrame.UsedUnevaluatedFormulaCache
                                || !TryMeasureIterationDependents(iteration, cacheKey, result, out dependentChange)) return false;
                        }
                    }

                    // A blank reference remains blank inside an expression. A formula
                    // cell stores its value, so dependants see the displayed numeric zero.
                    result = NormalizeLookupResult(result);
                    if (depthFrame.UsedUnevaluatedFormulaCache)
                        result = result.WithUnevaluatedFormulaCache();

                    evaluationDepth = depthFrame.MaximumChildDepth + 1;
                    _formulaCalculationContext?.RememberPreviewCacheEntry(cacheKey);
                    _formulaEvaluationCache[cacheKey] = (result, evaluationDepth);
                    evaluated = true;
                    return true;
                } finally {
                    _formulaEvaluationDepthFrames.Pop();
                    guard.Nested.RemoveAt(guard.Nested.Count - 1);
                    _formulaEvaluationStack.Remove(cacheKey);
                    if (!evaluated && guard.Suspended == null && _formulaCalculationContext?.IterationPreview == null)
                        guard.Failures[cacheKey] = (depthFrame.DependencyGuardBlocked, _formulaEvaluationStack.Count);
                    if (evaluated && _formulaEvaluationDepthFrames.Count > 0) {
                        _formulaEvaluationDepthFrames.Peek().IncludeChild(evaluationDepth);
                        if (result.IsUnevaluatedFormulaCache)
                            _formulaEvaluationDepthFrames.Peek().MarkUnevaluatedFormulaCache();
                    } else if (depthFrame.DependencyGuardBlocked && _formulaEvaluationDepthFrames.Count > 0) {
                        _formulaEvaluationDepthFrames.Peek().BlockByDependencyGuard();
                    }
                    if (depthFrame.DirectIteration != null) {
                        // A range captured during iteration can contain the previous value.
                        _formulaCalculationContext!.ForgetRanges();
                        depthFrame.DirectIteration = null;
                    }
                    FormulaEvaluationDepthFrame.Return(depthFrame);
                }
            } finally {
                _formulaEvaluationCellReference = previousCellReference;
                _scalarFormulaEvaluationDepth = previousScalarDepth;
                if (previousLexicalScope != null) _formulaLexicalScope = previousLexicalScope;
                _formulaShapeRow = previousShapeRow;
                _formulaShapeColumn = previousShapeColumn;
            }
        }

        /// <summary>
        /// The text a pass evaluates for a formula cell: the formula's relative shape when it has one, which every cell
        /// of the shape shares and which resolves its references against this cell. Array and dynamic-array formulas,
        /// whose results span other cells, keep their A1 text.
        /// </summary>
        private string GetFormulaShape(ExcelFormulaCell cell, string formula, string reference) {
            if (cell.HasCellMetaIndex
                || ExcelFormulaSyntaxCache.Current is not ExcelFormulaSyntaxCache syntaxCache
                || !ExcelA1.TryParseCellReferenceFast(reference, out int row, out int column)) return formula;
            string shape = cell.Record is ExcelXmlFormulaCellRecord record
                ? record.GetShape(syntaxCache, formula, row, column) : syntaxCache.GetShape(formula, row, column);
            if (!ReferenceEquals(shape, formula)) {
                _formulaShapeRow = row;
                _formulaShapeColumn = column;
            }
            return shape;
        }

        private void BlockCurrentFormulaByDependencyGuard() {
            if (_formulaEvaluationGuardState != null) {
                _formulaEvaluationGuardState.DependencyGuardBlocked = true;
            }

            if (_formulaEvaluationDepthFrames != null && _formulaEvaluationDepthFrames.Count > 0) {
                _formulaEvaluationDepthFrames.Peek().BlockByDependencyGuard();
            }
        }

        private string? GetFormulaCachedText(ExcelFormulaCell cell) {
            string? text = cell.ValueText;
            if (text != null && cell.ValueType == ExcelCellValueType.SharedString && cell.Record!.TryGetPosition(out int row, out int column))
                return FormulaModel.ReadValue(row, column).CachedText;
            return text != null && cell.ValueType == ExcelCellValueType.String
                ? Utilities.ExcelSanitizer.DecodeXString(text) : text;
        }

        /// <summary>
        /// Returns the formula text from a cell, if present.
        /// </summary>
        public string? GetFormulaText(int row, int column) {
            using Locking.ReadScope read = EnterCellReadLock();
            ExcelFormulaCell cell = GetFormulaCell(row, column);
            return !cell.HasFormula ? null : _excelDocument.ShowExternalWorkbookReferences(ResolveCellFormulaText(cell));
        }

        /// <summary>
        /// Tries to return a formula cell's cached value, decoding string escapes while retaining numeric text precision.
        /// </summary>
        public bool TryGetCachedFormulaValue(int row, int column, out string? value) {
            // A formula cell is always a DOM cell, so a stored cell stays stored.
            using Locking.ReadScope read = EnterCellReadLock();
            ExcelFormulaCell cell = GetFormulaCell(row, column);
            value = !cell.HasFormula ? null : ResolveRichValueError(cell, GetFormulaCachedText(cell));
            return value != null;
        }

        private bool HasSufficientFormulaExecutionStack() {
            try {
                System.Runtime.CompilerServices.RuntimeHelpers.EnsureSufficientExecutionStack();
                return true;
            } catch (InsufficientExecutionStackException) {
                // The innermost cell starts again with the whole stack. One that fills it alone stays uncalculated.
                TrySuspendFormulaChain(next: null);
                BlockCurrentFormulaByDependencyGuard();
                return false;
            }
        }

        private int _scalarFormulaEvaluationDepth;

        /// <param name="formula">The expression to calculate.</param>
        /// <param name="result">Its value.</param>
        /// <param name="takesFirst">Set for the outer call of an ordinary formula, which shows the first element of an array.</param>
        private bool TryEvaluateFormulaValueCore(string formula, out FormulaArgumentValue result, bool takesFirst = false) {
            result = default;
            if (string.IsNullOrWhiteSpace(formula) || formula.Length > MaxSupportedFormulaLength) {
                return false;
            }

            // The whole text is one call by its own name: it needs no prefix rewriting and is no literal or spill operand.
            if (!ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? functionCall)
                || !functionCall!.IsStoredByOwnName) {
                formula = NormalizeSupportedFunctionPrefix(formula);
                string literal = formula.Trim().TrimStart('=').Trim();
                if (literal.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || literal.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) {
                    result = FormulaArgumentValue.Boolean(literal.Equals("TRUE", StringComparison.OrdinalIgnoreCase));
                    return true;
                }
                if (TryGetSpillAnchorOperand(literal, out string spillAnchor)) {
                    if (!TryResolveSpillReference(spillAnchor, out _, out DynamicArrayPlan plan, out result))
                        return result.IsError;
                    if (plan.Array!.Length != 1) return false;
                    result = plan.Array.First.AsReferencedValue();
                    return true;
                }
                if (TryGetIntersectionOperand(literal, out string intersected)) return TryEvaluateImplicitIntersection(intersected, out result);
                ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(formula, out functionCall);
            }
            if (functionCall != null) {
                    string function = functionCall.UpperName;
                    string args = functionCall.Arguments;
                    if (t_formulaArrayMode == FormulaArrayMode.Ordinary) {
                        if (GetArgumentArrayMode(functionCall) is FormulaArrayMode argumentMode and not FormulaArrayMode.Ordinary) {
                            using var argumentScope = new FormulaArrayModeScope(argumentMode);
                            return TryEvaluateFormulaValueCore(formula, out result, takesFirst: true);
                        }
                    }
                    if (HasUnsettledArrayArgument(function, args) || NeedsOpenWorkbook(function, args)) return false;
                    if (functionCall.IsNumericCoreCall) goto NumericCore;
                    if (function == "IF") {
                        if (t_formulaArrayMode != FormulaArrayMode.ArrayArgument
                            || !HasIntersectedCondition(SplitFormulaArguments(args, preserveEmpty: true)[0])) return TryEvaluateIfValue(args, out result);
                        using var ordinary = new FormulaArrayModeScope(FormulaArrayMode.Ordinary);
                        return TryEvaluateIfValue(args, out result);
                    }
                    if (function == "MATCH" || function == "XMATCH") return TryEvaluateMatchValue(function, args, out result);
                    if (IsRegexTextFunction(function)) return TryEvaluateRegexTextScalar(function, args, out result);
                    if (function is "INT" or "MOD" or "SQRT" or "SIGN" or "TRUNC" or "ROUNDUP" or "ROUNDDOWN" or "EXP" or "LN" or "LOG" or "LOG10" or "CEILING" or "FLOOR" or "EVEN" or "ODD" or "FACT" or "COMBIN")
                        return function == "MOD" ? TryEvaluateScalarMod(args, out result) : TryEvaluateScalarMathValue(function, args, out result);
                    if (IsTrigonometryFunction(function)) return TryEvaluateTrigonometry(function, args, out result);
                    if (function is "GCD" or "LCM") return TryEvaluateIntegerAggregateValue(function, args, out result);
                    if (IsIntegerRadixFunction(function)) return TryEvaluateIntegerRadixFunction(function, args, out result);
                    if (IsBitwiseFunction(function)) return TryEvaluateBitwiseFunction(function, args, out result);
                    if (function is "QUOTIENT" or "FACTDOUBLE" or "SQRTPI") return TryEvaluateExtraScalarMath(function, args, out result);
                    if (function is "CEILING.PRECISE" or "FLOOR.PRECISE" or "ISO.CEILING") return TryEvaluatePreciseRounding(function, args, out result);
                    if (function[0] == 'G' && IsGammaFunction(function)) return TryEvaluateGammaValue(function, args, out result);
                    if (function[0] is 'D' or 'E' or 'G' && IsEngineeringScalar(function))
                        return TryEvaluateEngineeringScalar(function, args, out result);
                    if (function[0] == 'D' && IsDatabaseFunction(function)) return TryEvaluateDatabaseFunction(function, args, out result);
                    if (function == "PROB") return TryEvaluateProbabilityValue(args, out result);
                    if (IsSmoothingForecast(function)) return TryEvaluateSmoothingForecast(function, args, out result);
                    if (function == "SUMPRODUCT") return TryEvaluateSumProductValue(args, out result);
                    if (function is "FREQUENCY" or "MODE.MULT") {
                        bool evaluated = function == "FREQUENCY"
                            ? TryEvaluateFrequency(args, out FormulaArrayValue array)
                            : TryEvaluateModeMultiple(args, out array);
                        return evaluated && TryTakeSingleElement(array, takesFirst, out result);
                    }
                    if (function == "ISREF") return TryEvaluateIsReference(args, out result);
                    if (function == "TRIMRANGE") {
                        return TryEvaluateTrimRange(functionCall, 0, out FormulaArrayValue range) && TryTakeSingleElement(range, takesFirst, out result);
                    }
                    if (function == "AGGREGATE") return TryEvaluateAggregateValue(args, out result);
                    if (function == "SUBTOTAL") return TryEvaluateSubtotalValue(args, out result);
                    if (function is "IPMT" or "PPMT") return TryEvaluatePaymentSplitValue(function, args, out result);
                    if (IsDepreciationFunction(function)) return TryEvaluateDepreciationFunction(function, args, out result);
                    if (function is "RATE" or "IRR" or "XIRR" or "XNPV") return TryEvaluateCashFlowValue(function, args, out result);
                    if (function is "TBILLEQ" or "TBILLPRICE" or "TBILLYIELD") return TryEvaluateTreasuryBill(function, args, out result);
                    if (function is "COUPNCD" or "COUPPCD" or "COUPNUM" or "COUPDAYBS" or "COUPDAYS" or "COUPDAYSNC") return TryEvaluateBondCouponDate(function, args, out result);
                    if (function is "DISC" or "INTRATE" or "RECEIVED" or "PRICEDISC" or "YIELDDISC")
                        return TryEvaluateSecurityDiscount(function, args, out result);
                    if (function is "PRICEMAT" or "YIELDMAT") return TryEvaluateSecurityMaturity(function, args, out result);
                    if (function is "PRICE" or "YIELD" or "DURATION" or "MDURATION") return TryEvaluateRegularBond(function, args, out result);
                    if (function == "RANDBETWEEN") return TryEvaluateRandomBetweenValue(args, out result);
                    if (function == "RAND") return TryEvaluateRandomFraction(args, out result);
                    if (function is "MIRR" or "CUMIPMT" or "CUMPRINC")
                        return TryEvaluateCumulativeCashFlow(function, args, out result);
                    if (function == "LET") return TryEvaluateLetScalar(args, out result);
                    if (function == "LAMBDA") {
                        result = FormulaArgumentValue.Error("#CALC!");
                        return true;
                    }
                    if (function == "REDUCE") {
                        if (!TryEvaluateLambdaArrayFunction(function, args, 0, out FormulaArrayValue reduced)
                            || reduced.Length != 1) return false;
                        result = reduced.First;
                        return true;
                    }
                    if (function is "DOLLARDE" or "DOLLARFR" or "ISPMT")
                        return TryEvaluateFractionalFinance(function, args, out result);
                    if (function == "NETWORKDAYS.INTL") return TryEvaluateNetworkDaysIntl(args, out result);
                    if (function == "OFFSET") return TryEvaluateOffsetValue(args, out result);
                    if (function == "INDIRECT") return TryEvaluateIndirectValue(args, out result);
                    if (function == "LOOKUP") return TryEvaluateLookupFunctionValue(args, out result);
                    if (function == "ADDRESS") return TryEvaluateAddressValue(args, out result);
                    if (function == "AREAS") return TryEvaluateAreas(args, out result);
                    if (function == "HYPERLINK") return TryEvaluateHyperlink(args, out result);
                    if (IsDistributionFunction(function)) return TryEvaluateDistributionValue(function, args, out result);
                    if (IsCommonDistributionFunction(function)) return TryEvaluateCommonDistribution(function, args, out result);
                    if (IsBetaGammaDistribution(function)) return TryEvaluateBetaGammaDistribution(function, args, out result);
                    if (function is "CONFIDENCE" or "CONFIDENCE.NORM" or "CONFIDENCE.T") return TryEvaluateConfidence(function, args, out result);
                    if (function == "GETPIVOTDATA") return TryEvaluatePivotDataValue(args, out result);
                    if ((function == "TRUE" || function == "FALSE") && string.IsNullOrWhiteSpace(args)) {
                        bool boolean = function == "TRUE";
                        result = new FormulaArgumentValue(boolean ? 1 : 0, function, isBoolean: true);
                        return true;
                    }
                    if (function == "NA" && string.IsNullOrWhiteSpace(args)) {
                        result = FormulaArgumentValue.Error("#N/A");
                        return true;
                    }
                    if (function == "DATE") return TryEvaluateDateValue(args, out result);
                    if (function == "DATEDIF") return TryEvaluateDateDifValue(args, out result);
                    if (function == "IFERROR") return TryEvaluateIfErrorValue(args, out result);
                    if (function == "IFNA") return TryEvaluateIfNaValue(args, out result);

                    if (function == "XOR") return TryEvaluateExclusiveOr(args, out result);
                    if (function == "IFS") return TryEvaluateIfsValue(args, out result);
                    if (function == "SWITCH") return TryEvaluateSwitchValue(args, out result);
                    if (function == "CHOOSE") return TryEvaluateChooseValue(args, out result);
                    if (function == "ISOMITTED") return TryEvaluateIsOmitted(args, out result);

                    if (function == "ISBLANK" || function == "ISNUMBER" || function == "ISLOGICAL" || function == "ISTEXT"
                        || function == "ISERROR" || function == "ISERR" || function == "ISNA" || function == "ISFORMULA")
                        return TryEvaluateInfoFunction(function, args, out result);

                    if (function == "TYPE" || IsInformationProjection(function))
                        return TryEvaluateInformationValue(function, args, out result);

                    if (function == "AVERAGEA" || function == "MINA" || function == "MAXA")
                        return TryEvaluateAValueAggregate(function, args, out result);

                    if (functionCall.IsTextFunction) return TryEvaluateTextFunction(function, args, out result);

                    if (function == "VLOOKUP" || function == "HLOOKUP" || function == "XLOOKUP")
                        return TryEvaluateLookupValue(function, args, out result);

                    if (function == "INDEX") return TryEvaluateIndexValue(args, out result);
                    if (function is "SHEET" or "SHEETS") return TryEvaluateSheetInformation(function, args, out result);
                    if (IsComplexFunction(function)) return TryEvaluateComplexFunction(function, args, out result);
                    if (function == "CONVERT") return TryEvaluateConvert(args, out result);
                    if (IsBesselFunction(function)) return TryEvaluateBessel(function, args, out result);
                    if (IsSampleStatisticFunction(function)) return TryEvaluateSampleStatistic(function, args, out result);
                    if (IsNumberSystemFunction(function)) return TryEvaluateNumberSystem(function, args, out result);
                    if (IsTextFormattingFunction(function)) return TryEvaluateTextFormatting(function, args, out result);
                    if (IsOddSecurityFunction(function)) return TryEvaluateOddSecurity(function, args, out result);
                    if (IsMatrixArrayFunction(function)) {
                        return TryEvaluateMatrixArrayFunction(function, args, 0, out FormulaArrayValue matrix)
                            && TryTakeSingleElement(matrix, takesFirst, out result);
                    }
                    // TRANSPOSE turns a range only in a cell authored as an array.
                    if ((function != "TRANSPOSE" || t_formulaArrayMode == FormulaArrayMode.Ordinary && !ReadsRange(args)) && ExcelFormulaCapabilities.IsArrayFunction(function)) {
                        return TryEvaluateArrayValue(formula, 0, out FormulaArrayValue array) && TryTakeSingleElement(array, takesFirst, out result)
                            && !result.IsUnresolvedFormula;
                    }
                    functionCall.IsNumericCoreCall = true;
                }

            if (functionCall == null && formula.IndexOf('(') >= 0
                && TryGetLambdaInvocation(formula, out FormulaLambda lambda, out string lambdaArguments)) {
                if (!TryEvaluateLambdaCall(lambda, lambdaArguments, arrayContext: false, 0, out FormulaLexicalValue value)) return false;
                result = value.Scalar;
                return true;
            }

            if (functionCall == null && TryEvaluateCustomFormulaFunction(formula, out result)) {
                return true;
            }

            // INDEX and OFFSET, the only calls that yield a reference, returned above.
            if (functionCall == null && TryEvaluateSingleReferenceFormulaValue(formula, out result)) {
                return true;
            }

            NumericCore:
            if (TryEvaluateFormulaCore(formula, out double numeric, out FormulaArgumentValue error)) {
                bool isBoolean = functionCall != null && (functionCall.Name.Equals("AND", StringComparison.OrdinalIgnoreCase)
                    || functionCall.Name.Equals("OR", StringComparison.OrdinalIgnoreCase) || functionCall.Name.Equals("NOT", StringComparison.OrdinalIgnoreCase));
                result = FormulaArgumentValue.FromNumber(numeric, isBoolean);
                return true;
            }

            if (error.IsError) { result = error; return true; }

            return false;
        }

        /// <summary>
        /// Reads the one value of an array where a single value belongs. An ordinary formula takes the first of several.
        /// Inside a calculation over arrays the others would be lost, so that calculation has to handle them itself.
        /// </summary>
        private static bool TryTakeSingleElement(FormulaArrayValue array, bool takesFirst, out FormulaArgumentValue value) {
            value = array.First;
            return array.Length == 1 || takesFirst || t_formulaArrayMode == FormulaArrayMode.Ordinary;
        }

        private bool TryEvaluateFormula(string formula, out double result) {
            return TryEvaluateFormulaCore(formula, out result, out _);
        }

        private bool TryEvaluateFormulaCore(string formula, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            if (string.IsNullOrWhiteSpace(formula) || formula.Length > MaxSupportedFormulaLength) {
                return false;
            }

            formula = NormalizeSupportedFunctionPrefix(formula);
            ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? functionCall);
            if (functionCall != null) {
                    string function = functionCall.UpperName;
                    string args = functionCall.Arguments;
                    if (NeedsOpenWorkbook(function, args)) return false;
                    if (IsRangeAggregateFunction(function)) {
                        bool aggregated = TryEvaluateRangeAggregate(function, args, out result, out error, out bool handled);
                        if (handled) return aggregated;
                    }
                    if (function is "INT" or "MOD" or "SQRT" or "SIGN" or "TRUNC" or "ROUNDUP" or "ROUNDDOWN" or "EXP" or "LN" or "LOG" or "LOG10" or "CEILING" or "FLOOR" or "EVEN" or "ODD" or "FACT" or "COMBIN") {
                        bool success = function == "MOD" ? TryEvaluateScalarMod(args, out FormulaArgumentValue value)
                            : TryEvaluateScalarMathValue(function, args, out value);
                        if (!success) return false;
                        if (value.IsError) { error = value; return false; }
                        result = value.Number!.Value;
                        return true;
                    }
                    if (function[0] is 'D' or 'E' or 'G' && IsEngineeringScalar(function)) {
                        if (!TryEvaluateEngineeringScalar(function, args, out FormulaArgumentValue value)) return false;
                        if (value.IsError) { error = value; return false; }
                        result = value.Number!.Value;
                        return true;
                    }
                    if (function[0] == 'G' && IsGammaFunction(function)) {
                        if (!TryEvaluateGammaValue(function, args, out FormulaArgumentValue value)) return false;
                        if (value.IsError) { error = value; return false; }
                        result = value.Number!.Value;
                        return true;
                    }
                    if (function is "GCD" or "LCM" or "PROB" or "RANDBETWEEN" or "RAND" or "OFFSET" or "INDIRECT" or "LOOKUP" || IsDistributionFunction(function) || IsSmoothingForecast(function)) {
                        bool evaluated = function is "GCD" or "LCM" ? TryEvaluateIntegerAggregateValue(function, args, out FormulaArgumentValue value)
                            : function == "PROB" ? TryEvaluateProbabilityValue(args, out value)
                            : IsSmoothingForecast(function) ? TryEvaluateSmoothingForecast(function, args, out value)
                            : function == "RANDBETWEEN" ? TryEvaluateRandomBetweenValue(args, out value)
                            : function == "RAND" ? TryEvaluateRandomFraction(args, out value)
                            : function == "INDIRECT" ? TryEvaluateIndirectValue(args, out value)
                            : function == "LOOKUP" ? TryEvaluateLookupFunctionValue(args, out value)
                            : function == "OFFSET" ? TryEvaluateOffsetValue(args, out value)
                            : TryEvaluateDistributionValue(function, args, out value);
                        if (!evaluated) return false;
                        if (value.IsError) { error = value; return false; }
                        if (!value.Number.HasValue) return false;
                        result = value.Number.Value;
                        return true;
                    }
                    if (function == "ISOMITTED") {
                        if (!TryEvaluateIsOmitted(args, out FormulaArgumentValue omitted)) return false;
                        result = omitted.Number!.Value;
                        return true;
                    }

                    if (function == "IFERROR" || function == "IFNA") {
                        if (!TryEvaluateErrorFallback(function, args, out result)) {
                            return false;
                        }

                        return true;
                    }

                    if (function == "IF") {
                        if (!TryEvaluateIf(args, out result)) {
                            return false;
                        }

                        return true;
                    }

                    if (function == "IFS") {
                        if (!TryEvaluateIfsValue(args, out FormulaArgumentValue ifsResult) || !ifsResult.Number.HasValue) {
                            return false;
                        }

                        result = ifsResult.Number.Value;
                        return true;
                    }

                    if (function == "SWITCH") {
                        if (!TryEvaluateSwitchValue(args, out FormulaArgumentValue switchResult) || !switchResult.Number.HasValue) {
                            return false;
                        }

                        result = switchResult.Number.Value;
                        return true;
                    }

                    if (function == "CHOOSE") {
                        if (!TryEvaluateChooseValue(args, out FormulaArgumentValue chooseResult) || !chooseResult.Number.HasValue) {
                            return false;
                        }

                        result = chooseResult.Number.Value;
                        return true;
                    }

                    if (function == "ISBLANK" || function == "ISNUMBER" || function == "ISLOGICAL" || function == "ISTEXT" || function == "ISERROR" || function == "ISERR" || function == "ISNA" || function == "ISFORMULA") {
                        if (!TryEvaluateInfoFunction(function, args, out FormulaArgumentValue infoResult) || !infoResult.Number.HasValue) {
                            return false;
                        }

                        result = infoResult.Number.Value;
                        return true;
                    }

                    if (function == "AND" || function == "OR") {
                        if (!TryEvaluateLogical(args, useAnd: function == "AND", out bool logicalResult)) {
                            return false;
                        }

                        result = logicalResult ? 1d : 0d;
                        return true;
                    }

                    if (function == "TYPE" || IsInformationProjection(function)) {
                        if (!TryEvaluateInformationValue(function, args, out FormulaArgumentValue value)) return false;
                        if (value.IsError) { error = value; return false; }
                        result = value.Number!.Value;
                        return true;
                    }

                    if (function == "NOT") {
                        if (!TryEvaluateNot(args, out bool logicalResult)) {
                            return false;
                        }

                        result = logicalResult ? 1d : 0d;
                        return true;
                    }

                    if (function == "COUNTBLANK") {
                        return TryEvaluateCountBlank(args, out result);
                    }

                    if (function == "ROW" || function == "COLUMN" || function == "ROWS" || function == "COLUMNS") {
                        return TryEvaluateReferenceShapeFunction(function, args, out result);
                    }

                    if (function == "COUNTIF" || function == "SUMIF" || function == "AVERAGEIF") {
                        return TryEvaluateConditionalAggregate(function, args, out result, out error);
                    }

                    if (function == "COUNTIFS" || function == "SUMIFS" || function == "AVERAGEIFS" || function == "MINIFS" || function == "MAXIFS") {
                        return TryEvaluateMultiCriteriaAggregate(function, args, out result, out error);
                    }

                    if (function == "NETWORKDAYS.INTL") {
                        if (!TryEvaluateNetworkDaysIntl(args, out FormulaArgumentValue value)) return false;
                        if (value.IsError) { error = value; return false; }
                        result = value.Number!.Value;
                        return true;
                    }

                    if (function == "DATE" || function == "TIME" || function == "DATEVALUE" || function == "TIMEVALUE" || function == "TODAY" || function == "NOW"
                        || function == "YEAR" || function == "MONTH" || function == "DAY"
                        || function == "HOUR" || function == "MINUTE" || function == "SECOND"
                        || function == "DATEDIF" || function == "YEARFRAC"
                        || function == "EDATE" || function == "EOMONTH" || function == "DAYS" || function == "DAYS360"
                        || function == "WEEKDAY" || function == "WEEKNUM" || function == "ISOWEEKNUM" || function == "NETWORKDAYS"
                        || function == "WORKDAY" || function == "WORKDAY.INTL") {
                        return TryEvaluateDateTimeFunction(function, args, out result, out error);
                    }

                    if (function == "SUMPRODUCT") {
                        return TryEvaluateSumProduct(args, out result);
                    }

                    if (IsPairedStatistic(function)) {
                        if (!TryEvaluatePairedStatistics(function, args, out FormulaArgumentValue value)) return false;
                        if (value.IsError) { error = value; return false; }
                        result = value.Number!.Value;
                        return true;
                    }

                    if (functionCall.IsLegacyStatistic) {
                        return TryEvaluateCompatibilityStatistic(function, args, out result, out error);
                    }

                    if (function == "STDEV.S" || function == "STDEV.P" || function == "VAR.S" || function == "VAR.P"
                        || function == "MODE.SNGL" || function == "MODE" || function == "GEOMEAN" || function == "HARMEAN"
                        || function == "AVEDEV" || function == "DEVSQ") {
                        return TryEvaluateStatisticalFunction(function, args, out result);
                    }

                    if (function == "PMT" || function == "PV" || function == "FV" || function == "NPER" || function == "NPV") {
                        return TryEvaluateFinancialFunction(function, args, out result);
                    }

                    if (IsDepreciationFunction(function)) {
                        if (!TryEvaluateDepreciationFunction(function, args, out FormulaArgumentValue value)) return false;
                        if (value.IsError) { error = value; return false; }
                        result = value.Number!.Value;
                        return true;
                    }

                    if (function is "EFFECT" or "NOMINAL" or "RRI" or "PDURATION" or "FVSCHEDULE") {
                        return TryEvaluateCompoundGrowth(function, args, out result, out error);
                    }

                    if (function is "IPMT" or "PPMT" or "RATE" or "IRR" or "XIRR" or "XNPV" or "MIRR" or "CUMIPMT" or "CUMPRINC"
                        or "DOLLARDE" or "DOLLARFR" or "ISPMT") {
                        FormulaArgumentValue paymentResult;
                        bool evaluated = function switch {
                            "IPMT" or "PPMT" => TryEvaluatePaymentSplitValue(function, args, out paymentResult),
                            "MIRR" or "CUMIPMT" or "CUMPRINC" => TryEvaluateCumulativeCashFlow(function, args, out paymentResult),
                            "DOLLARDE" or "DOLLARFR" or "ISPMT" => TryEvaluateFractionalFinance(function, args, out paymentResult),
                            _ => TryEvaluateCashFlowValue(function, args, out paymentResult)
                        };
                        if (!evaluated) return false;
                        if (paymentResult.IsError) { error = paymentResult; return false; }
                        result = paymentResult.Number!.Value;
                        return true;
                    }

                    if (function == "VLOOKUP" || function == "HLOOKUP" || function == "XLOOKUP") {
                        return TryEvaluateLookupFunction(function, args, out result);
                    }

                    if (function == "INDEX") {
                        if (!TryEvaluateIndexValue(args, out FormulaArgumentValue indexValue) || !indexValue.Number.HasValue) {
                            return false;
                        }

                        result = indexValue.Number.Value;
                        return true;
                    }

                    if (function == "MATCH" || function == "XMATCH") {
                        if (!TryEvaluateMatchValue(function, args, out FormulaArgumentValue value)) return false;
                        if (value.IsError) { error = value; return false; }
                        if (!value.Number.HasValue) return false;
                        result = value.Number.Value;
                        return true;
                    }

                    if (functionCall.IsTextFunction) {
                        if (!TryEvaluateTextFunction(function, args, out FormulaArgumentValue textFunctionResult)) return false;
                        if (textFunctionResult.IsError) { error = textFunctionResult; return false; }
                        if (!textFunctionResult.Number.HasValue) return false;
                        result = textFunctionResult.Number.Value;
                        return true;
                    }

                    if (function == "AVERAGEA" || function == "MINA" || function == "MAXA") {
                        if (!TryEvaluateAValueAggregate(function, args, out FormulaArgumentValue aggregate) || !aggregate.Number.HasValue) return false;
                        result = aggregate.Number.Value;
                        return true;
                    }

                    if (function == "LARGE" || function == "SMALL") {
                        return TryEvaluateRankedAggregate(function, args, out result);
                    }

                    // What Excel reads for an omitted argument here isn't documented.
                    if (function is "PRODUCT" or "MEDIAN" or "CEILING.MATH" or "FLOOR.MATH" && HasOmittedArgument(args)) return false;
                    if (!TryResolveFormulaArguments(args, out var values,
                        allowThreeDimensionalRanges: AcceptsThreeDimensionalFormulaArguments(function))) {
                        return false;
                    }
                    foreach (FormulaArgumentValue value in values) {
                        if (value.IsUnresolvedFormula) return false;
                    }
                    // COUNT leaves out a reference that is an error like any other.
                    if (_formulaReferenceError.IsError && function == "COUNT") _formulaReferenceError = default;
                    if (_formulaReferenceError.IsError) { error = _formulaReferenceError; return false; }
                    // A range where one value belongs gives the cell beside the formula, not the error of another cell.
                    if (t_formulaArrayMode == FormulaArrayMode.Ordinary && IsElementwiseArgument(function, 0)
                        && HasRangeWhereOneValueBelongs(SplitFormulaArguments(args), values)) return false;

                    if (function == "COUNTA") {
                        result = values.Count(v => v.HasValue || !string.IsNullOrEmpty(v.Text));
                        return true;
                    }

                    if (function != "COUNT") {
                        foreach (FormulaArgumentValue value in values) {
                            if (value.IsError) { error = value; return false; }
                        }
                    }


                    bool numericReferencesOnly = function is "SUM" or "AVERAGE" or "MIN" or "MAX" or "COUNT" or "PRODUCT" or "MEDIAN" or "SUMSQ";
                    var numbers = new List<double>(values.Count);
                    foreach (FormulaArgumentValue argument in values) {
                        FormulaArgumentValue v = numericReferencesOnly ? argument : NormalizeLookupResult(argument);
                        if (v.Number.HasValue && (!numericReferencesOnly || v.IsNumericAggregateValue)) numbers.Add(v.Number.Value);
                    }
                    if (function == "COUNT") {
                        result = numbers.Count;
                        return true;
                    }

                    if (function == "ABS") {
                        if (numbers.Count != 1) {
                            return false;
                        }

                        result = Math.Abs(numbers[0]);
                        return true;
                    }

                    if (function == "ROUND") {
                        if (numbers.Count != 2 || !TryGetSupportedDecimalPlaces(numbers[1], out int digits)) {
                            return false;
                        }

                        result = RoundAtDigits(numbers[0], digits, MidpointRounding.AwayFromZero);
                        return true;
                    }

                    if (function == "MROUND") {
                        if (numbers.Count != 2) return false;
                        if (Math.Sign(numbers[0]) * Math.Sign(numbers[1]) < 0) return FailFormula("#NUM!");
                        return TryEvaluateMRound(numbers[0], numbers[1], out result);
                    }

                    if (function == "CEILING.MATH" || function == "FLOOR.MATH") {
                        if (numbers.Count < 1 || numbers.Count > 3 || !TryEvaluateMathRoundFunction(function, numbers, out result)) {
                            return false;
                        }

                        return true;
                    }

                    if (function == "POWER") {
                        if (numbers.Count != 2) {
                            return false;
                        }

                        FormulaArgumentValue power = RaiseFormulaNumber(numbers[0], numbers[1]);
                        if (power.IsError) { error = power; return false; }
                        result = power.Number!.Value;
                        return true;
                    }

                    if (function == "PI") {
                        if (numbers.Count != 0) {
                            return false;
                        }

                        result = Math.PI;
                        return true;
                    }

                    if (function == "RADIANS" || function == "DEGREES") {
                        if (numbers.Count != 1) {
                            return false;
                        }

                        result = function == "RADIANS" ? numbers[0] * Math.PI / 180d : numbers[0] * 180d / Math.PI;
                        return true;
                    }

                    if (numbers.Count == 0) {
                        if (function is "SUM" or "SUMSQ" or "MIN" or "MAX" or "PRODUCT") return true;
                        if (function == "AVERAGE") error = FormulaArgumentValue.Error("#DIV/0!");
                        else if (function == "MEDIAN") error = FormulaArgumentValue.Error("#NUM!");
                        return false;
                    }

                    if (function == "SUM") result = numbers.Sum();
                    else if (function == "AVERAGE") result = numbers.Average();
                    else if (function == "MIN") result = numbers.Min();
                    else if (function == "MAX") result = numbers.Max();
                    else if (function == "PRODUCT") result = numbers.Aggregate(1d, (current, value) => current * value);
                    else if (function == "SUMSQ") result = numbers.Sum(value => value * value);
                    else if (function == "MEDIAN") result = CalculateMedian(numbers);
                    else return false;
                    return true;
                }

                if (TryEvaluateCustomFormulaFunction(formula, out FormulaArgumentValue customResult)
                    && customResult.Number.HasValue) {
                    result = customResult.Number.Value;
                    return true;
                }

                if (ExcelFormulaExpressionParser.TryParseArithmetic(formula, out ExcelFormulaBinaryExpressionSyntax? binary)) {
                    if (!TryResolveNumericOperand(binary!.Left, out double left)
                        || !TryResolveNumericOperand(binary.Right, out double right)) {
                        return false;
                    }

                    switch (binary.Operator) {
                        case "+":
                            result = left + right;
                            return true;
                        case "-":
                            result = left - right;
                            return true;
                        case "*":
                            result = left * right;
                            return true;
                        case "/":
                            if (Math.Abs(right) < double.Epsilon) return false;
                            result = left / right;
                            return true;
                    }
            }

            return false;
        }

    }
}
