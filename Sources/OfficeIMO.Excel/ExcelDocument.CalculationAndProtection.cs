using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Collections.Concurrent;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private long _formulaInputMutationVersion;
        private long _formulaAuthoredMutationVersion;
        // The versions when the workbook finished loading: projecting a binary workbook writes its cells one by one.
        private long _loadedFormulaInputVersion;
        private long _loadedFormulaAuthoredVersion;
        private bool _requestedCalculationForStaleResults;
        private readonly ConcurrentDictionary<Uri, long> _formulaRecalculationVersions = new();
        private readonly ConcurrentDictionary<Uri, long> _formulaAuthoredRecalculationVersions = new();
        // Authoring a formula records both versions at once, so one entry per cell holds them.
        private readonly FormulaAuthoredVersionMap _formulaAuthoredVersions = new();
        private readonly FormulaCellVersionMap<long> _formulaCellRecalculationVersions = new();
        private readonly FormulaCellVersionMap<long> _formulaCellDependencyRecalculationVersions = new();

        /// <summary>The input-mutation version a formula was authored at, and its dependency version.</summary>
        internal readonly struct FormulaAuthoredVersions {
            internal FormulaAuthoredVersions(long input, long dependency) {
                Input = input;
                Dependency = dependency;
            }

            internal long Input { get; }
            internal long Dependency { get; }
        }

        /// <summary>
        /// Formula calculation and cached-result policy used during save.
        /// </summary>
        public ExcelCalculationOptions Calculation { get; } = new ExcelCalculationOptions();

        internal void MarkFormulaInputMutation() {
            Interlocked.Increment(ref _formulaInputMutationVersion);
        }

        /// <summary>Treats the formula results stored in the loaded file as current until a cell changes.</summary>
        private void MarkFormulaCachesLoaded() {
            _loadedFormulaInputVersion = Interlocked.Read(ref _formulaInputMutationVersion);
            _loadedFormulaAuthoredVersion = Interlocked.Read(ref _formulaAuthoredMutationVersion);
        }

        /// <summary>Whether a value or formula changed since loading, so a stored result that was not calculated may be out of date.</summary>
        internal bool HasFormulaMutationsSinceLoad =>
            Interlocked.Read(ref _formulaInputMutationVersion) > _loadedFormulaInputVersion
            || Interlocked.Read(ref _formulaAuthoredMutationVersion) > _loadedFormulaAuthoredVersion;

        /// <summary>
        /// Whether the only calculation request in the workbook is the one <see cref="UpdateStaleResultRequest"/> added, which
        /// concerns the cells that depend on a formula without a calculated result and not every formula.
        /// </summary>
        internal bool RequestedCalculationForStaleResults => _requestedCalculationForStaleResults;

        /// <summary>
        /// Asks the next application to calculate the workbook when results were calculated from a stored value that may be
        /// out of date, and withdraws that request once a workbook pass finds none.
        /// </summary>
        internal void UpdateStaleResultRequest(bool hasStaleResults, bool wholeWorkbook) {
            if (hasStaleResults == _requestedCalculationForStaleResults || !hasStaleResults && !wholeWorkbook) return;
            EditWorkbookMarkup(workbook => {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode properties = workbook.Child(ns, "calcPr");
                if (!hasStaleResults) {
                    _requestedCalculationForStaleResults = false;
                    if (properties.IsNone) return false;
                    properties.SetBooleanAttribute("fullCalcOnLoad", null);
                    return true;
                }
                if (properties.BooleanAttribute("fullCalcOnLoad") == true || properties.BooleanAttribute("forceFullCalc") == true) return false;
                if (properties.IsNone) {
                    properties = workbook.CreateElement(ns, "calcPr");
                    OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
                }
                properties.SetBooleanAttribute("fullCalcOnLoad", true);
                _requestedCalculationForStaleResults = true;
                return true;
            }, preserveCalculationChain: true);
        }

        internal long CaptureFormulaInputMutationVersion() =>
            Interlocked.Read(ref _formulaInputMutationVersion);

        internal FormulaMutationState CaptureFormulaMutationState() => new FormulaMutationState(
            Interlocked.Read(ref _formulaInputMutationVersion),
            Interlocked.Read(ref _formulaAuthoredMutationVersion),
            new Dictionary<Uri, long>(_formulaRecalculationVersions),
            new Dictionary<Uri, long>(_formulaAuthoredRecalculationVersions),
            _formulaAuthoredVersions.Snapshot(),
            _formulaCellRecalculationVersions.Snapshot(),
            _formulaCellDependencyRecalculationVersions.Snapshot());

        internal void RestoreFormulaMutationState(FormulaMutationState state) {
            ArgumentNullException.ThrowIfNull(state);
            Interlocked.Exchange(ref _formulaInputMutationVersion, state.InputMutationVersion);
            Interlocked.Exchange(ref _formulaAuthoredMutationVersion, state.AuthoredMutationVersion);
            RestoreFormulaMutationDictionary(_formulaRecalculationVersions, state.RecalculationVersions);
            RestoreFormulaMutationDictionary(_formulaAuthoredRecalculationVersions, state.AuthoredRecalculationVersions);
            _formulaAuthoredVersions.Restore(state.AuthoredVersions);
            _formulaCellRecalculationVersions.Restore(state.CellRecalculationVersions);
            _formulaCellDependencyRecalculationVersions.Restore(state.CellDependencyRecalculationVersions);
        }

        private static void RestoreFormulaMutationDictionary<TKey>(
            ConcurrentDictionary<TKey, long> target,
            IReadOnlyDictionary<TKey, long> snapshot) where TKey : notnull {
            target.Clear();
            foreach (KeyValuePair<TKey, long> item in snapshot) target[item.Key] = item.Value;
        }

        internal sealed class FormulaMutationState {
            internal FormulaMutationState(
                long inputMutationVersion,
                long authoredMutationVersion,
                IReadOnlyDictionary<Uri, long> recalculationVersions,
                IReadOnlyDictionary<Uri, long> authoredRecalculationVersions,
                IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions> authoredVersions,
                IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), long> cellRecalculationVersions,
                IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), long> cellDependencyRecalculationVersions) {
                InputMutationVersion = inputMutationVersion;
                AuthoredMutationVersion = authoredMutationVersion;
                RecalculationVersions = recalculationVersions;
                AuthoredRecalculationVersions = authoredRecalculationVersions;
                AuthoredVersions = authoredVersions;
                CellRecalculationVersions = cellRecalculationVersions;
                CellDependencyRecalculationVersions = cellDependencyRecalculationVersions;
            }

            internal long InputMutationVersion { get; }
            internal long AuthoredMutationVersion { get; }
            internal IReadOnlyDictionary<Uri, long> RecalculationVersions { get; }
            internal IReadOnlyDictionary<Uri, long> AuthoredRecalculationVersions { get; }
            internal IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), FormulaAuthoredVersions> AuthoredVersions { get; }
            internal IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), long> CellRecalculationVersions { get; }
            internal IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), long> CellDependencyRecalculationVersions { get; }
        }

        /// <summary>
        /// Per-cell formula versions. Each authored or recalculated formula adds entries, and a lock over one
        /// dictionary stores them in its entry array instead of allocating a node per entry as a concurrent map does.
        /// </summary>
        private sealed class FormulaCellVersionMap<TValue> where TValue : struct {
            private readonly Dictionary<(Uri WorksheetUri, string CellReference), TValue> _versions = new(FormulaCellKeyComparer.Instance);

            internal TValue this[(Uri WorksheetUri, string CellReference) key] {
                set {
                    lock (_versions) _versions[key] = value;
                }
            }

            internal bool TryGetValue((Uri WorksheetUri, string CellReference) key, out TValue value) {
                lock (_versions) return _versions.TryGetValue(key, out value);
            }

            internal Dictionary<(Uri WorksheetUri, string CellReference), TValue> Snapshot() {
                lock (_versions) return new Dictionary<(Uri WorksheetUri, string CellReference), TValue>(_versions, FormulaCellKeyComparer.Instance);
            }

            internal bool Any(Func<(Uri WorksheetUri, string CellReference), TValue, bool> predicate) {
                lock (_versions) {
                    foreach (KeyValuePair<(Uri WorksheetUri, string CellReference), TValue> item in _versions) {
                        if (predicate(item.Key, item.Value)) return true;
                    }
                }
                return false;
            }

            internal void Restore(IReadOnlyDictionary<(Uri WorksheetUri, string CellReference), TValue> snapshot) {
                lock (_versions) {
                    _versions.Clear();
                    foreach (KeyValuePair<(Uri WorksheetUri, string CellReference), TValue> item in snapshot) _versions[item.Key] = item.Value;
                }
            }
        }

        /// <summary>Hashes the cell text only, because hashing a part URI per formula dominated authoring.</summary>
        private sealed class FormulaCellKeyComparer : IEqualityComparer<(Uri WorksheetUri, string CellReference)> {
            internal static readonly FormulaCellKeyComparer Instance = new();

            public bool Equals((Uri WorksheetUri, string CellReference) left, (Uri WorksheetUri, string CellReference) right) =>
                string.Equals(left.CellReference, right.CellReference, StringComparison.Ordinal)
                && (ReferenceEquals(left.WorksheetUri, right.WorksheetUri) || left.WorksheetUri == right.WorksheetUri);

            public int GetHashCode((Uri WorksheetUri, string CellReference) key) => StringComparer.Ordinal.GetHashCode(key.CellReference);
        }

        internal void MarkFormulaAuthored(
            Uri worksheetUri,
            string cellReference,
            bool retainedCachedValue = false) {
            long inputVersion = Interlocked.Read(ref _formulaInputMutationVersion);
            long dependencyVersion = Interlocked.Increment(ref _formulaAuthoredMutationVersion);
            _formulaAuthoredVersions.Set(worksheetUri, cellReference, new FormulaAuthoredVersions(inputVersion, dependencyVersion));
            if (retainedCachedValue) MarkFormulaInputMutation();
        }

        /// <summary>Records an authored formula by its cell coordinates, which needs no address text.</summary>
        internal void MarkFormulaAuthored(Uri worksheetUri, int row, int column, bool retainedCachedValue) {
            long inputVersion = Interlocked.Read(ref _formulaInputMutationVersion);
            long dependencyVersion = Interlocked.Increment(ref _formulaAuthoredMutationVersion);
            _formulaAuthoredVersions.Set(worksheetUri, row, column, new FormulaAuthoredVersions(inputVersion, dependencyVersion));
            if (retainedCachedValue) MarkFormulaInputMutation();
        }

        internal bool HasFormulaInputMutationsAfterFormulaBaseline(Uri worksheetUri, string cellReference) {
            long mutationVersion = Interlocked.Read(ref _formulaInputMutationVersion);
            if (mutationVersion == 0) {
                return false;
            }

            long baseline = 0;
            if (_formulaRecalculationVersions.TryGetValue(worksheetUri, out long recalculationVersion)) {
                baseline = recalculationVersion;
            }
            if (_formulaAuthoredVersions.TryGetValue((worksheetUri, cellReference), out FormulaAuthoredVersions authored)
                && authored.Input > baseline) {
                baseline = authored.Input;
            }
            if (_formulaCellRecalculationVersions.TryGetValue((worksheetUri, cellReference), out long cellRecalculationVersion)
                && cellRecalculationVersion > baseline) {
                baseline = cellRecalculationVersion;
            }

            return mutationVersion > baseline;
        }

        internal void MarkFormulaSheetRecalculated(Uri worksheetUri, long mutationVersion) {
            _formulaRecalculationVersions[worksheetUri] = mutationVersion;
            _formulaAuthoredRecalculationVersions[worksheetUri] =
                Interlocked.Read(ref _formulaAuthoredMutationVersion);
        }

        internal void MarkFormulaCellRecalculated(
            Uri worksheetUri,
            string cellReference,
            long mutationVersion) {
            var key = (worksheetUri, cellReference);
            _formulaCellRecalculationVersions[key] = mutationVersion;
            _formulaCellDependencyRecalculationVersions[key] =
                Interlocked.Read(ref _formulaAuthoredMutationVersion);
        }

        internal long GetFormulaDependencyBaseline(Uri worksheetUri, string cellReference) {
            long baseline = 0;
            if (_formulaAuthoredRecalculationVersions.TryGetValue(worksheetUri, out long recalculationVersion)) {
                baseline = recalculationVersion;
            }
            if (_formulaAuthoredVersions.TryGetValue((worksheetUri, cellReference), out FormulaAuthoredVersions authored)
                && authored.Dependency > baseline) {
                baseline = authored.Dependency;
            }
            if (_formulaCellDependencyRecalculationVersions.TryGetValue(
                    (worksheetUri, cellReference),
                    out long cellRecalculationVersion)
                && cellRecalculationVersion > baseline) {
                baseline = cellRecalculationVersion;
            }
            return baseline;
        }

        internal bool HasFormulaDependencyMutationAfter(
            Uri worksheetUri,
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn,
            long baseline) {
            long cellCount = (long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1);
            if (cellCount <= 4096L) {
                for (int row = firstRow; row <= lastRow; row++) {
                    for (int column = firstColumn; column <= lastColumn; column++) {
                        if (_formulaAuthoredVersions.TryGetValue(worksheetUri, row, column, out FormulaAuthoredVersions authored)
                            && authored.Dependency > baseline) {
                            return true;
                        }
                    }
                }
                return false;
            }

            return _formulaAuthoredVersions.AnyDependencyAfter(worksheetUri, firstRow, firstColumn, lastRow, lastColumn, baseline);
        }

        /// <summary>
        /// Returns true when workbook-level structure or window protection is present.
        /// </summary>
        public bool IsWorkbookProtected => ReadWorkbookMarkup(workbook => {
            OfficeXmlNode protection = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "workbookProtection");
            return protection.BooleanAttribute("lockStructure") == true || protection.BooleanAttribute("lockWindows") == true;
        });

        /// <summary>
        /// Protects workbook structure/window metadata. This is not file encryption.
        /// </summary>
        public void ProtectWorkbook(ExcelWorkbookProtectionOptions? options = null) {
            var opts = options ?? new ExcelWorkbookProtectionOptions();
            string? hash = ExcelProtectionHash.ResolveLegacyHash(opts.Password, opts.LegacyPasswordHash);
            EditWorkbookMarkup(workbook => {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode protection = workbook.Child(ns, "workbookProtection");
                if (protection.IsNone) {
                    protection = workbook.CreateElement(ns, "workbookProtection");
                    OpenXmlWorkbookElementOrder.InsertInOrder(workbook, protection);
                }

                protection.SetBooleanAttribute("lockStructure", opts.ProtectStructure);
                protection.SetBooleanAttribute("lockWindows", opts.ProtectWindows);
                protection.SetAttribute("workbookPassword", hash);
                // The new password replaces the salted hash of the one before.
                foreach (string name in new[] { "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount" }) protection.SetAttribute(name, null);
                return true;
            }, preserveCalculationChain: true);
        }

        /// <summary>
        /// Removes workbook protection. Null removes all workbook protection metadata; options remove only the
        /// restrictions they select (<see cref="ExcelWorkbookProtectionOptions.ProtectStructure"/>,
        /// <see cref="ExcelWorkbookProtectionOptions.ProtectWindows"/>) and keep the others and their password hashes.
        /// </summary>
        /// <param name="options">The restrictions to remove; null removes all of them.</param>
        public void UnprotectWorkbook(ExcelWorkbookProtectionOptions? options = null) {
            bool structure = options?.ProtectStructure ?? true;
            bool windows = options?.ProtectWindows ?? true;
            if (!structure && !windows) {
                throw new ArgumentException("Select at least one workbook restriction to remove.");
            }

            if (IsPackageDeferred && _deferredReadOnly
                && !ReadWorkbookMarkup(workbook => workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "workbookProtection").Exists)) return;

            EditWorkbookMarkup(workbook => {
                OfficeXmlNode protection = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "workbookProtection");
                if (protection.IsNone) return false;
                if (structure && windows) {
                    protection.Remove();
                    return true;
                }

                if (structure) protection.SetBooleanAttribute("lockStructure", false);
                if (windows) protection.SetBooleanAttribute("lockWindows", false);
                if (protection.BooleanAttribute("lockStructure") != true
                    && protection.BooleanAttribute("lockWindows") != true
                    && protection.BooleanAttribute("lockRevision") != true) {
                    protection.Remove();
                }
                return true;
            }, preserveCalculationChain: true);
        }

        /// <summary>
        /// Marks all formulas dirty so Excel-compatible applications recalculate them on open.
        /// </summary>
        public void InvalidateFormulas() {
            foreach (var sheet in Sheets) {
                sheet.InvalidateFormulas();
            }

            ConfigureFullCalculationOnOpen();
        }

        /// <summary>
        /// Removes cached values from all formula cells.
        /// </summary>
        public void ClearCachedFormulaResults() {
            foreach (var sheet in Sheets) {
                sheet.ClearCachedFormulaResults();
            }
        }

        /// <summary>
        /// Evaluates supported formulas and writes cached values.
        /// </summary>
        public int Calculate() {
            return Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelSheet? pendingSheet = MaterializePendingDirectCellValueSheetIfNeeded();
                using var context = new ExcelSheet.FormulaCalculationContext(workbookPass: true);
                int count = 0;
                if (pendingSheet != null) count += pendingSheet.Calculate(context);
                foreach (var sheet in GetSheetsForLockedOperation()) {
                    if (pendingSheet != null && string.Equals(sheet.Name, pendingSheet.Name, StringComparison.OrdinalIgnoreCase)) continue;
                    count += sheet.Calculate(context);
                }
                UpdateStaleResultRequest(context.HasStaleResults, wholeWorkbook: true);
                if (count > 0) RefreshStoredChartValues();
                return count;
            });
        }

        // Charts keep a copy of the values they draw, which previews and other viewers show instead of the cells.
        internal void RefreshStoredChartValues() {
            if (LoadedPackageHasNoCharts()) return;
            var sheets = new Dictionary<string, ExcelSheet>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) sheets[sheet.Name] = sheet;
            foreach (ExcelPartRef drawing in ExcelPartRef.WorksheetParts(this).Concat(ExcelPartRef.ChartsheetParts(this))
                .Select(part => part.Drawings).Where(part => part.Exists).Distinct().ToList()) {
                foreach (ExcelPartRef chart in drawing.PartsOfKind(ExcelPartKind.Chart)) {
                    ExcelChartUtils.RefreshStoredValues(chart, name => sheets.TryGetValue(name, out ExcelSheet? sheet) ? sheet : null);
                }
            }
        }

        /// <summary>
        /// Inspects formula cells across all worksheets without changing workbook contents.
        /// </summary>
        public ExcelFormulaInspection InspectFormulas() => InspectFormulas(evaluateSupport: true);

        internal ExcelFormulaInspection InspectFormulas(bool evaluateSupport) {
            var formulas = new List<ExcelFormulaCellInfo>();
            var names = new List<string>();
            foreach (ExcelFormulaSheetEntry entry in FormulaWorkbookModel.SheetEntries()) {
                if (entry.IsWorksheet && entry.Name != null) names.Add(entry.Name);
            }
            // Each sheet is found through the model the workbook reads at that moment: inspecting one sheet can open
            // the package (a saved pivot table, say), and the sheets after it are then read through the model.
            foreach (string name in names) {
                if (FindSheetForFormulas(name) is { } sheet) formulas.AddRange(sheet.GetFormulaCells(evaluateSupport));
            }

            return new ExcelFormulaInspection(formulas);
        }

        /// <summary>
        /// Requests a full workbook recalculation when the file is opened.
        /// </summary>
        public void ConfigureFullCalculationOnOpen() => EditWorkbookMarkup(workbook => {
            _requestedCalculationForStaleResults = false;
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode properties = workbook.Child(ns, "calcPr");
            if (properties.Exists) properties.Remove();
            else properties = workbook.CreateElement(ns, "calcPr");
            OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
            // forceFullCalc is left as the file has it: with it Excel calculates everything on every change, not once.
            properties.SetBooleanAttribute("fullCalcOnLoad", true);
            return true;
        }, preserveCalculationChain: true);

        internal void ApplyCalculationPolicyBeforeSave(ExcelSaveOptions? options) {
            if (ShouldEvaluateFormulasBeforeSave(options)) {
                Calculate();
            } else if (ShouldClearCachedFormulaResultsBeforeSave(options)) {
                ClearCachedFormulaResults();
            }

            if (ShouldMarkFormulasDirtyBeforeSave(options)) {
                InvalidateFormulas();
            }

            if (ShouldForceFullCalculationOnOpen(options)) {
                ConfigureFullCalculationOnOpen();
            }
        }

        private bool ShouldEvaluateFormulasBeforeSave(ExcelSaveOptions? options) {
            return Calculation.EvaluateFormulasBeforeSave || options?.EvaluateFormulasBeforeSave == true;
        }

        private bool ShouldClearCachedFormulaResultsBeforeSave(ExcelSaveOptions? options) {
            return Calculation.ClearCachedFormulaResultsBeforeSave || options?.ClearCachedFormulaResultsBeforeSave == true;
        }

        private bool ShouldMarkFormulasDirtyBeforeSave(ExcelSaveOptions? options) {
            return Calculation.MarkFormulasDirtyBeforeSave || options?.MarkFormulasDirtyBeforeSave == true;
        }

        private bool ShouldForceFullCalculationOnOpen(ExcelSaveOptions? options) {
            return Calculation.ForceFullCalculationOnOpen || options?.ForceFullCalculationOnOpen == true;
        }

        private bool HasCalculationSaveWork(ExcelSaveOptions? options) {
            return ShouldEvaluateFormulasBeforeSave(options)
                || ShouldClearCachedFormulaResultsBeforeSave(options)
                || ShouldMarkFormulasDirtyBeforeSave(options)
                || ShouldForceFullCalculationOnOpen(options);
        }
    }
}
