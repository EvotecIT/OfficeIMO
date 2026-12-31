using System.Text;

namespace OfficeIMO.Excel {
    /// <summary>Observable lifecycle states for a formula cell.</summary>
    [Flags]
    public enum ExcelFormulaStates {
        /// <summary>No formula state.</summary>
        None = 0,

        /// <summary>The package contains authored formula text.</summary>
        Authored = 1,

        /// <summary>The package contains a cached result.</summary>
        Cached = 2,

        /// <summary>The formula is supported, cached, and not marked dirty.</summary>
        Evaluated = 4,

        /// <summary>The formula requests recalculation.</summary>
        Dirty = 8,

        /// <summary>Evaluation is deferred because the cache is absent, dirty, or unsupported.</summary>
        Deferred = 16,

        /// <summary>The OfficeIMO evaluator cannot calculate the authored expression.</summary>
        Unsupported = 32
    }

    /// <summary>Array and dynamic-array metadata associated with a formula owner cell.</summary>
    public sealed class ExcelFormulaArrayInfo {
        internal ExcelFormulaArrayInfo(string range, bool isDynamic, bool isCollapsed, uint? metadataIndex) {
            Range = range;
            IsDynamic = isDynamic;
            IsCollapsed = isCollapsed;
            MetadataIndex = metadataIndex;
        }

        /// <summary>Authored spill or array range.</summary>
        public string Range { get; }

        /// <summary>Whether Office dynamic-array metadata is associated with the formula.</summary>
        public bool IsDynamic { get; }

        /// <summary>Whether the dynamic-array metadata marks the result collapsed.</summary>
        public bool IsCollapsed { get; }

        /// <summary>Workbook cell-metadata index, when present.</summary>
        public uint? MetadataIndex { get; }
    }

    /// <summary>
    /// Workbook or worksheet formula inspection result.
    /// </summary>
    public sealed class ExcelFormulaInspection {
        internal ExcelFormulaInspection(IReadOnlyList<ExcelFormulaCellInfo> formulas) {
            Formulas = formulas;
            TotalFormulas = formulas.Count;
            SupportedFormulas = formulas.Count(formula => formula.IsSupportedByOfficeIMO);
            UnsupportedFormulas = TotalFormulas - SupportedFormulas;
            MissingCachedResults = formulas.Count(formula => !formula.HasCachedValue);
            DirtyFormulas = formulas.Count(formula => formula.IsDirty);
            VolatileFormulas = formulas.Count(formula => formula.IsVolatile);
            ExternalReferenceFormulas = formulas.Count(formula => formula.HasExternalReference);
            DependencyGraph = ExcelFormulaDependencyGraph.Create(formulas);
            DependencyIssueCount = formulas.Sum(formula => formula.DependencyIssues.Count) +
                DependencyGraph.CircularReferenceCount +
                (DependencyGraph.AnalysisTruncated ? 1 : 0);
        }

        /// <summary>Formula cells discovered in workbook order.</summary>
        public IReadOnlyList<ExcelFormulaCellInfo> Formulas { get; }

        /// <summary>Total formula count.</summary>
        public int TotalFormulas { get; }

        /// <summary>Formula count supported by OfficeIMO's lightweight evaluator.</summary>
        public int SupportedFormulas { get; }

        /// <summary>Formula count that must be preserved, cached, or recalculated by Excel.</summary>
        public int UnsupportedFormulas { get; }

        /// <summary>Formula cells without cached results.</summary>
        public int MissingCachedResults { get; }

        /// <summary>Formula cells marked dirty for recalculation.</summary>
        public int DirtyFormulas { get; }

        /// <summary>Formula count that uses a known volatile function such as <c>NOW</c> or <c>INDIRECT</c>.</summary>
        public int VolatileFormulas { get; }

        /// <summary>Formula count whose text contains an opening bracket, which marks external-workbook and structured table references.</summary>
        public int ExternalReferenceFormulas { get; }

        /// <summary>Total dependency issues found across formula cells.</summary>
        public int DependencyIssueCount { get; }

        /// <summary>Workbook-level graph of formula cells, direct dependencies, and formula dependents.</summary>
        public ExcelFormulaDependencyGraph DependencyGraph { get; }

        /// <summary>True when every formula can be evaluated by OfficeIMO's lightweight evaluator.</summary>
        public bool AllSupported => TotalFormulas == SupportedFormulas;

        /// <summary>True when every formula has a cached result.</summary>
        public bool AllHaveCachedResults => MissingCachedResults == 0;

        /// <summary>True when any formula dependency issue was detected.</summary>
        public bool HasDependencyIssues => DependencyIssueCount > 0;

        /// <summary>Describes the formula patterns supported by OfficeIMO's lightweight evaluator.</summary>
        public ExcelFormulaCapabilities Capabilities => ExcelFormulaCapabilities.Current;

        /// <summary>
        /// Throws when any formula is outside OfficeIMO's lightweight evaluator support.
        /// </summary>
        public ExcelFormulaInspection EnsureAllSupported() {
            if (UnsupportedFormulas > 0) {
                var unsupported = Formulas
                    .Where(formula => !formula.IsSupportedByOfficeIMO)
                    .Select(formula => $"{formula.SheetName}!{formula.CellReference}")
                    .ToArray();
                throw new InvalidOperationException("Unsupported formulas: " + string.Join(", ", unsupported));
            }

            return this;
        }

        /// <summary>
        /// Throws when any formula lacks a cached result.
        /// </summary>
        public ExcelFormulaInspection EnsureAllHaveCachedResults() {
            if (MissingCachedResults > 0) {
                var missing = Formulas
                    .Where(formula => !formula.HasCachedValue)
                    .Select(formula => $"{formula.SheetName}!{formula.CellReference}")
                    .ToArray();
                throw new InvalidOperationException("Formula cells without cached results: " + string.Join(", ", missing));
            }

            return this;
        }

        /// <summary>
        /// Throws when any formula dependency issue is detected.
        /// </summary>
        public ExcelFormulaInspection EnsureNoDependencyIssues() {
            if (DependencyIssueCount > 0) {
                var issues = Formulas
                    .Where(formula => formula.DependencyIssues.Count > 0)
                    .Select(formula => $"{formula.SheetName}!{formula.CellReference}: {string.Join("; ", formula.DependencyIssues)}")
                    .Concat(DependencyGraph.CircularReferences.Select(circular => $"Circular reference: {string.Join(" -> ", circular.References)}"))
                    .Concat(DependencyGraph.AnalysisTruncated
                        ? new[] { DependencyGraph.AnalysisTruncationReason! }
                        : Array.Empty<string>())
                    .ToArray();
                throw new InvalidOperationException("Formula dependency issues: " + string.Join(", ", issues));
            }

            return this;
        }

        /// <summary>
        /// Returns a compact Markdown report of formula support and cache status.
        /// </summary>
        public string ToMarkdown() {
            var builder = new StringBuilder();
            builder.AppendLine("# Excel Formula Inspection");
            builder.AppendLine();
            builder.AppendLine($"Total formulas: {TotalFormulas}");
            builder.AppendLine($"Supported formulas: {SupportedFormulas}");
            builder.AppendLine($"Unsupported formulas: {UnsupportedFormulas}");
            builder.AppendLine($"Missing cached results: {MissingCachedResults}");
            builder.AppendLine($"Dirty formulas: {DirtyFormulas}");
            builder.AppendLine($"Dependency issues: {DependencyIssueCount}");
            builder.AppendLine($"Maximum formula dependency depth: {DependencyGraph.MaxDependencyDepth}");
            builder.AppendLine($"Circular reference groups: {DependencyGraph.CircularReferenceCount}");
            builder.AppendLine($"Dependency graph analysis complete: {(DependencyGraph.AnalysisTruncated ? "no" : "yes")}");
            builder.AppendLine();
            builder.AppendLine("| Sheet | Cell | Formula | Supported | Cached | Dirty | Dependencies | Dependency issues | Reason |");
            builder.AppendLine("| --- | --- | --- | --- | --- | --- | --- | --- | --- |");

            foreach (ExcelFormulaCellInfo formula in Formulas) {
                builder.Append("| ");
                builder.Append(EscapeMarkdownCell(formula.SheetName));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(formula.CellReference));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(formula.Formula));
                builder.Append(" | ");
                builder.Append(formula.IsSupportedByOfficeIMO ? "yes" : "no");
                builder.Append(" | ");
                builder.Append(formula.HasCachedValue ? "yes" : "no");
                builder.Append(" | ");
                builder.Append(formula.IsDirty ? "yes" : "no");
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", formula.Dependencies)));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", formula.DependencyIssues)));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(formula.UnsupportedReason ?? string.Empty));
                builder.AppendLine(" |");
            }

            return builder.ToString();
        }

        private static string EscapeMarkdownCell(string value) {
            return value.Replace("\\", "\\\\").Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
        }
    }

    /// <summary>
    /// Workbook-level dependency graph built from formula inspection metadata.
    /// </summary>
    public sealed class ExcelFormulaDependencyGraph {
        private const int MaximumFormulaDependenciesPerCell = 4096;
        private const int MaximumFormulaGraphEdges = 100_000;
        private readonly Dictionary<string, ExcelFormulaDependencyNode> _nodesByReference;

        private ExcelFormulaDependencyGraph(
            IReadOnlyList<ExcelFormulaDependencyNode> nodes,
            IReadOnlyList<ExcelFormulaCircularReference> circularReferences,
            int maximumDependencyDepth,
            string? analysisTruncationReason) {
            Nodes = nodes;
            CircularReferences = circularReferences;
            MaxDependencyDepth = maximumDependencyDepth;
            AnalysisTruncationReason = analysisTruncationReason;
            _nodesByReference = nodes.ToDictionary(node => node.Reference, StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>Formula nodes in workbook order.</summary>
        public IReadOnlyList<ExcelFormulaDependencyNode> Nodes { get; }

        /// <summary>Total formula nodes in the graph.</summary>
        public int NodeCount => Nodes.Count;

        /// <summary>Total direct formula-to-formula dependency edges.</summary>
        public int EdgeCount => Nodes.Sum(node => node.FormulaDependencies.Count);

        /// <summary>Longest resolvable formula-to-formula dependency chain, counting formula cells.</summary>
        public int MaxDependencyDepth { get; }

        /// <summary>Circular formula-reference groups detected in the workbook.</summary>
        public IReadOnlyList<ExcelFormulaCircularReference> CircularReferences { get; }

        /// <summary>Total circular formula-reference groups.</summary>
        public int CircularReferenceCount => CircularReferences.Count;

        /// <summary>True when one or more circular formula-reference groups were detected.</summary>
        public bool HasCircularReferences => CircularReferenceCount > 0;

        /// <summary>True when resource limits stopped dependency-edge discovery before the graph was complete.</summary>
        public bool AnalysisTruncated => AnalysisTruncationReason != null;

        /// <summary>Reason dependency-edge discovery was truncated, or null when the graph is complete.</summary>
        public string? AnalysisTruncationReason { get; }

        /// <summary>True when at least one formula node has dependency diagnostics.</summary>
        public bool HasDependencyIssues => AnalysisTruncated || HasCircularReferences || Nodes.Any(node => node.HasDependencyIssues);

        internal static ExcelFormulaDependencyGraph Create(IReadOnlyList<ExcelFormulaCellInfo> formulas) {
            var builders = new Dictionary<string, ExcelFormulaDependencyNodeBuilder>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelFormulaCellInfo formula in formulas) {
                string reference = FormatReference(formula.SheetName, formula.CellReference);
                if (builders.ContainsKey(reference)) {
                    continue;
                }

                builders.Add(reference, new ExcelFormulaDependencyNodeBuilder(
                    reference,
                    formula.SheetName,
                    NormalizeCellReference(formula.CellReference),
                    formula.Dependencies,
                    formula.DependencyIssues));
            }

            var formulaCellsBySheet = new Dictionary<string, List<FormulaCellIndexEntry>>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelFormulaDependencyNodeBuilder builder in builders.Values) {
                var cell = ExcelA1.ParseCellRef(builder.CellReference);
                if (cell.Row <= 0 || cell.Col <= 0) {
                    continue;
                }

                if (!formulaCellsBySheet.TryGetValue(builder.SheetName, out List<FormulaCellIndexEntry>? entries)) {
                    entries = new List<FormulaCellIndexEntry>();
                    formulaCellsBySheet.Add(builder.SheetName, entries);
                }

                entries.Add(new FormulaCellIndexEntry(cell.Row, cell.Col, builder.Reference));
            }
            foreach (List<FormulaCellIndexEntry> entries in formulaCellsBySheet.Values) {
                entries.Sort((left, right) => {
                    int rowComparison = left.Row.CompareTo(right.Row);
                    return rowComparison != 0 ? rowComparison : left.Column.CompareTo(right.Column);
                });
            }

            int remainingGraphEdges = MaximumFormulaGraphEdges;
            string? analysisTruncationReason = null;
            foreach (ExcelFormulaCellInfo formula in formulas) {
                string sourceReference = FormatReference(formula.SheetName, formula.CellReference);
                int formulaDependencyCount = 0;
                bool formulaTruncated = false;
                bool graphTruncated = false;
                foreach (string dependency in formula.Dependencies) {
                    using IEnumerator<string> targets = FindCoveredFormulaReferences(
                        dependency,
                        builders,
                        formulaCellsBySheet).GetEnumerator();
                    while (targets.MoveNext()) {
                        if (remainingGraphEdges == 0) {
                            graphTruncated = true;
                            analysisTruncationReason =
                                $"Formula dependency graph exceeded the global limit of {MaximumFormulaGraphEdges} edges.";
                            break;
                        }
                        if (formulaDependencyCount == MaximumFormulaDependenciesPerCell) {
                            formulaTruncated = true;
                            analysisTruncationReason ??=
                                $"One or more formulas exceeded the limit of {MaximumFormulaDependenciesPerCell} formula dependencies.";
                            break;
                        }
                        string targetReference = targets.Current;
                        if (builders.TryGetValue(sourceReference, out ExcelFormulaDependencyNodeBuilder? sourceNode)
                            && builders.TryGetValue(targetReference, out ExcelFormulaDependencyNodeBuilder? dependencyNode)) {
                            if (sourceNode.FormulaDependencies.Add(targetReference)) {
                                dependencyNode.Dependents.Add(sourceReference);
                                formulaDependencyCount++;
                                remainingGraphEdges--;
                            }
                        }
                    }
                    if (graphTruncated || formulaTruncated) break;
                }
                if (graphTruncated) break;
            }

            ExcelFormulaDependencyAnalysisResult analysis = ExcelFormulaDependencyAnalysis.Analyze(
                builders.ToDictionary(
                    pair => pair.Key,
                    pair => (IReadOnlyCollection<string>)pair.Value.FormulaDependencies,
                    StringComparer.OrdinalIgnoreCase));
            var nodes = builders.Values
                .Select(builder => builder.ToNode(
                    analysis.Depths.TryGetValue(builder.Reference, out int depth) ? depth : (int?)null,
                    analysis.CircularReferences.Contains(builder.Reference)))
                .ToList();
            var circularReferences = analysis.CircularReferenceGroups
                .Select(references => new ExcelFormulaCircularReference(references))
                .ToList();
            return new ExcelFormulaDependencyGraph(
                nodes,
                circularReferences,
                analysis.MaxDepth,
                analysisTruncationReason);
        }

        /// <summary>
        /// Finds a formula dependency node by worksheet name and cell reference.
        /// </summary>
        public ExcelFormulaDependencyNode? FindNode(string sheetName, string cellReference) {
            string reference = FormatReference(sheetName, cellReference);
            return _nodesByReference.TryGetValue(reference, out ExcelFormulaDependencyNode? node) ? node : null;
        }

        /// <summary>
        /// Returns a compact Markdown report of formula dependencies and dependents.
        /// </summary>
        public string ToMarkdown() {
            var builder = new StringBuilder();
            builder.AppendLine("# Excel Formula Dependency Graph");
            builder.AppendLine();
            builder.AppendLine($"Formula nodes: {NodeCount}");
            builder.AppendLine($"Formula dependency edges: {EdgeCount}");
            builder.AppendLine($"Maximum dependency depth: {MaxDependencyDepth}");
            builder.AppendLine($"Circular reference groups: {CircularReferenceCount}");
            builder.AppendLine($"Analysis complete: {(AnalysisTruncated ? "no" : "yes")}");
            if (AnalysisTruncationReason != null) builder.AppendLine($"Analysis issue: {AnalysisTruncationReason}");
            builder.AppendLine();
            builder.AppendLine("| Formula | Dependencies | Formula dependencies | Dependents | Depth | Circular | Dependency issues |");
            builder.AppendLine("| --- | --- | --- | --- | --- | --- | --- |");

            foreach (ExcelFormulaDependencyNode node in Nodes) {
                builder.Append("| ");
                builder.Append(EscapeMarkdownCell(node.Reference));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", node.Dependencies)));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", node.FormulaDependencies)));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", node.Dependents)));
                builder.Append(" | ");
                builder.Append(node.DependencyDepth?.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "unresolved");
                builder.Append(" | ");
                builder.Append(node.IsCircular ? "yes" : "no");
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", node.DependencyIssues)));
                builder.AppendLine(" |");
            }

            return builder.ToString();
        }

        private static IEnumerable<string> FindCoveredFormulaReferences(
            string dependency,
            IReadOnlyDictionary<string, ExcelFormulaDependencyNodeBuilder> builders,
            IReadOnlyDictionary<string, List<FormulaCellIndexEntry>> formulaCellsBySheet) {
            if (!TrySplitQualifiedReference(dependency, out string dependencySheet, out string dependencyAddress)) {
                yield break;
            }

            string normalizedDependency = dependencyAddress.Replace("$", string.Empty);
            if (ExcelA1.TryParseRange(normalizedDependency, out int r1, out int c1, out int r2, out int c2)) {
                if (!formulaCellsBySheet.TryGetValue(dependencySheet, out List<FormulaCellIndexEntry>? entries)) {
                    yield break;
                }

                int index = FindFirstFormulaRow(entries, r1);
                for (; index < entries.Count && entries[index].Row <= r2; index++) {
                    FormulaCellIndexEntry entry = entries[index];
                    if (entry.Column >= c1 && entry.Column <= c2) {
                        yield return entry.Reference;
                    }
                }

                yield break;
            }

            if (ExcelA1.TryParseWholeColumnRange(normalizedDependency, out c1, out c2)) {
                if (!formulaCellsBySheet.TryGetValue(dependencySheet, out List<FormulaCellIndexEntry>? entries)) {
                    yield break;
                }

                foreach (FormulaCellIndexEntry entry in entries) {
                    if (entry.Column >= c1 && entry.Column <= c2) {
                        yield return entry.Reference;
                    }
                }

                yield break;
            }

            if (ExcelA1.TryParseWholeRowRange(normalizedDependency, out r1, out r2)) {
                if (!formulaCellsBySheet.TryGetValue(dependencySheet, out List<FormulaCellIndexEntry>? entries)) {
                    yield break;
                }

                int index = FindFirstFormulaRow(entries, r1);
                for (; index < entries.Count && entries[index].Row <= r2; index++) {
                    yield return entries[index].Reference;
                }

                yield break;
            }

            var dependencyCell = ExcelA1.ParseCellRef(normalizedDependency);
            if (dependencyCell.Row <= 0 || dependencyCell.Col <= 0) {
                yield break;
            }

            string targetReference = FormatReference(
                dependencySheet,
                ExcelA1.CellReference(dependencyCell.Row, dependencyCell.Col));
            if (builders.ContainsKey(targetReference)) {
                yield return targetReference;
            }
        }

        private static int FindFirstFormulaRow(IReadOnlyList<FormulaCellIndexEntry> entries, int minimumRow) {
            int low = 0;
            int high = entries.Count;
            while (low < high) {
                int middle = low + ((high - low) / 2);
                if (entries[middle].Row < minimumRow) {
                    low = middle + 1;
                } else {
                    high = middle;
                }
            }

            return low;
        }

        private static bool TrySplitQualifiedReference(string reference, out string sheetName, out string address) {
            sheetName = string.Empty;
            address = string.Empty;
            if (string.IsNullOrWhiteSpace(reference)) {
                return false;
            }

            int separator = reference.LastIndexOf('!');
            if (separator <= 0 || separator == reference.Length - 1) {
                return false;
            }

            sheetName = reference.Substring(0, separator).Trim();
            address = reference.Substring(separator + 1).Trim();
            return sheetName.Length > 0 && address.Length > 0;
        }

        private static string FormatReference(string sheetName, string cellReference) {
            return sheetName + "!" + NormalizeCellReference(cellReference);
        }

        private static string NormalizeCellReference(string cellReference) {
            string normalized = (cellReference ?? string.Empty).Trim().Replace("$", string.Empty);
            var parsed = ExcelA1.ParseCellRef(normalized);
            return parsed.Row > 0 && parsed.Col > 0
                ? ExcelA1.CellReference(parsed.Row, parsed.Col)
                : normalized;
        }

        private static string EscapeMarkdownCell(string value) {
            return value.Replace("\\", "\\\\").Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
        }

        private sealed class FormulaCellIndexEntry {
            internal FormulaCellIndexEntry(int row, int column, string reference) {
                Row = row;
                Column = column;
                Reference = reference;
            }

            internal int Row { get; }
            internal int Column { get; }
            internal string Reference { get; }
        }

        private sealed class ExcelFormulaDependencyNodeBuilder {
            internal ExcelFormulaDependencyNodeBuilder(
                string reference,
                string sheetName,
                string cellReference,
                IReadOnlyList<string> dependencies,
                IReadOnlyList<string> dependencyIssues) {
                Reference = reference;
                SheetName = sheetName;
                CellReference = cellReference;
                Dependencies = dependencies;
                DependencyIssues = dependencyIssues;
                FormulaDependencies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                Dependents = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            }

            internal string Reference { get; }
            internal string SheetName { get; }
            internal string CellReference { get; }
            internal IReadOnlyList<string> Dependencies { get; }
            internal IReadOnlyList<string> DependencyIssues { get; }
            internal HashSet<string> FormulaDependencies { get; }
            internal HashSet<string> Dependents { get; }

            internal ExcelFormulaDependencyNode ToNode(int? dependencyDepth, bool isCircular) {
                return new ExcelFormulaDependencyNode(
                    Reference,
                    SheetName,
                    CellReference,
                    Dependencies,
                    FormulaDependencies.OrderBy(dependency => dependency, StringComparer.OrdinalIgnoreCase).ToList(),
                    Dependents.OrderBy(dependent => dependent, StringComparer.OrdinalIgnoreCase).ToList(),
                    DependencyIssues,
                    dependencyDepth,
                    isCircular);
            }
        }
    }

    /// <summary>
    /// Formula cell node in a workbook-level dependency graph.
    /// </summary>
    public sealed class ExcelFormulaDependencyNode {
        internal ExcelFormulaDependencyNode(
            string reference,
            string sheetName,
            string cellReference,
            IReadOnlyList<string> dependencies,
            IReadOnlyList<string> formulaDependencies,
            IReadOnlyList<string> dependents,
            IReadOnlyList<string> dependencyIssues,
            int? dependencyDepth,
            bool isCircular) {
            Reference = reference;
            SheetName = sheetName;
            CellReference = cellReference;
            Dependencies = dependencies;
            FormulaDependencies = formulaDependencies;
            Dependents = dependents;
            DependencyIssues = dependencyIssues;
            DependencyDepth = dependencyDepth;
            IsCircular = isCircular;
        }

        /// <summary>Qualified formula cell reference, such as Sheet1!A1.</summary>
        public string Reference { get; }

        /// <summary>Worksheet name.</summary>
        public string SheetName { get; }

        /// <summary>A1 cell reference.</summary>
        public string CellReference { get; }

        /// <summary>Direct A1/range dependencies detected for this formula.</summary>
        public IReadOnlyList<string> Dependencies { get; }

        /// <summary>Formula cells directly referenced by this formula cell.</summary>
        public IReadOnlyList<string> FormulaDependencies { get; }

        /// <summary>Formula cells that directly depend on this formula cell.</summary>
        public IReadOnlyList<string> Dependents { get; }

        /// <summary>Dependency diagnostics associated with this formula cell.</summary>
        public IReadOnlyList<string> DependencyIssues { get; }

        /// <summary>
        /// Resolvable dependency depth for this formula cell, or null when a circular dependency prevents a finite depth.
        /// </summary>
        public int? DependencyDepth { get; }

        /// <summary>True when this formula cell participates directly in a circular reference.</summary>
        public bool IsCircular { get; }

        /// <summary>True when dependency diagnostics found one or more issues.</summary>
        public bool HasDependencyIssues => IsCircular || DependencyIssues.Count > 0;
    }

    /// <summary>
    /// A strongly connected group of formula cells that forms a circular reference.
    /// </summary>
    public sealed class ExcelFormulaCircularReference {
        internal ExcelFormulaCircularReference(IReadOnlyList<string> references) {
            References = references;
        }

        /// <summary>Qualified formula cell references in ordinal order.</summary>
        public IReadOnlyList<string> References { get; }
    }

    /// <summary>
    /// Formula metadata for a single worksheet cell.
    /// </summary>
    public sealed class ExcelFormulaCellInfo {
        internal ExcelFormulaCellInfo(
            string sheetName,
            string cellReference,
            string formula,
            string? cachedValue,
            bool isDirty,
            bool isSupportedByOfficeIMO,
            string? unsupportedReason,
            IReadOnlyList<string>? dependencies = null,
            IReadOnlyList<string>? dependencyIssues = null,
            ExcelFormulaArrayInfo? array = null) {
            SheetName = sheetName;
            CellReference = cellReference;
            Formula = formula;
            CachedValue = cachedValue;
            IsDirty = isDirty;
            IsSupportedByOfficeIMO = isSupportedByOfficeIMO;
            UnsupportedReason = unsupportedReason;
            Dependencies = dependencies ?? System.Array.Empty<string>();
            DependencyIssues = dependencyIssues ?? System.Array.Empty<string>();
            Array = array;
            ExcelFormulaStates state = ExcelFormulaStates.Authored;
            if (cachedValue != null) state |= ExcelFormulaStates.Cached;
            if (isDirty) state |= ExcelFormulaStates.Dirty;
            if (!isSupportedByOfficeIMO) state |= ExcelFormulaStates.Unsupported;
            if (isSupportedByOfficeIMO && cachedValue != null && !isDirty) state |= ExcelFormulaStates.Evaluated;
            if (cachedValue == null || isDirty || !isSupportedByOfficeIMO) state |= ExcelFormulaStates.Deferred;
            State = state;
        }

        /// <summary>Worksheet name.</summary>
        public string SheetName { get; }

        /// <summary>A1 cell reference.</summary>
        public string CellReference { get; }

        /// <summary>Formula text without forcing a leading equals sign.</summary>
        public string Formula { get; }

        /// <summary>Cached cell value, if present.</summary>
        public string? CachedValue { get; }

        /// <summary>True when a cached result is present.</summary>
        public bool HasCachedValue => CachedValue != null;

        /// <summary>True when the formula is marked for recalculation.</summary>
        public bool IsDirty { get; }

        /// <summary>True when OfficeIMO's lightweight evaluator can currently calculate this formula.</summary>
        public bool IsSupportedByOfficeIMO { get; }

        /// <summary>Reason a formula is not supported by OfficeIMO's lightweight evaluator.</summary>
        public string? UnsupportedReason { get; }

        /// <summary>Direct A1/range dependencies detected in the formula.</summary>
        public IReadOnlyList<string> Dependencies { get; }

        /// <summary>Dependency diagnostics such as circular references or missing cached formula dependencies.</summary>
        public IReadOnlyList<string> DependencyIssues { get; }

        /// <summary>True when dependency diagnostics found one or more issues.</summary>
        public bool HasDependencyIssues => DependencyIssues.Count > 0;

        /// <summary>Explicit authored/cache/evaluation lifecycle state flags.</summary>
        public ExcelFormulaStates State { get; }

        /// <summary>Array or dynamic-array metadata, when the cell owns an array formula.</summary>
        public ExcelFormulaArrayInfo? Array { get; }

        /// <summary>True when the cell owns Office dynamic-array metadata.</summary>
        public bool IsDynamicArray => Array?.IsDynamic == true;

        /// <summary>Reference-aware syntax tree for the authored formula.</summary>
        public ExcelFormulaSyntaxTree SyntaxTree => ExcelFormulaSyntaxTree.Parse(Formula);

        /// <summary>Distinct cell, range and name references written in the formula, in first-use order.</summary>
        public IReadOnlyList<string> References => EnsureSyntaxSummary().References;

        /// <summary>Distinct function names called by the formula, in first-use order.</summary>
        public IReadOnlyList<string> Functions => EnsureSyntaxSummary().Functions;

        /// <summary>True when the formula calls a known volatile function such as <c>NOW</c>, <c>RAND</c>, <c>OFFSET</c> or <c>INDIRECT</c>.</summary>
        public bool IsVolatile => EnsureSyntaxSummary().IsVolatile;

        /// <summary>True when the formula text contains an opening bracket, which marks an external workbook or a structured table reference.</summary>
        public bool HasExternalReference => Formula.IndexOf('[') >= 0;

        private FormulaSyntaxSummary? _syntaxSummary;

        private FormulaSyntaxSummary EnsureSyntaxSummary() {
            if (_syntaxSummary != null) return _syntaxSummary;
            ExcelFormulaSyntaxTree tree = SyntaxTree;
            string[] references = tree.Nodes.OfType<ExcelFormulaReferenceSyntax>()
                .Select(reference => reference.Text)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            string[] functions = tree.Nodes.OfType<ExcelFormulaFunctionSyntax>()
                .Select(function => function.Name)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            bool isVolatile = functions.Any(function => ExcelDocument.WorkbookIntelligenceFunctions.Volatile.Contains(function));
            return _syntaxSummary = new FormulaSyntaxSummary(references, functions, isVolatile);
        }

        private sealed class FormulaSyntaxSummary {
            internal FormulaSyntaxSummary(IReadOnlyList<string> references, IReadOnlyList<string> functions, bool isVolatile) {
                References = references;
                Functions = functions;
                IsVolatile = isVolatile;
            }

            internal IReadOnlyList<string> References { get; }
            internal IReadOnlyList<string> Functions { get; }
            internal bool IsVolatile { get; }
        }
    }

    /// <summary>
    /// Describes the current formula calculation support in OfficeIMO.Excel.
    /// </summary>
    public sealed class ExcelFormulaCapabilities {
        private static readonly string[] Functions = { "SUM", "AVERAGE", "AVERAGEA", "MIN", "MINA", "MAX", "MAXA", "COUNT", "COUNTA", "COUNTBLANK", "SUBTOTAL", "COUNTIF", "SUMIF", "AVERAGEIF", "COUNTIFS", "SUMIFS", "AVERAGEIFS", "MINIFS", "MAXIFS", "PRODUCT", "MEDIAN", "LARGE", "SMALL", "MODE.SNGL", "MODE", "GEOMEAN", "HARMEAN", "AVEDEV", "DEVSQ", "SUMXMY2", "SUMX2MY2", "SUMX2PY2", "SUMSQ", "SUMPRODUCT", "PROB", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC", "PERCENTRANK.INC", "PERCENTRANK.EXC", "RANK.EQ", "RANK.AVG", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "CORREL", "SLOPE", "INTERCEPT", "RSQ", "FORECAST.LINEAR", "STDEV", "STDEVP", "VAR", "VARP", "PERCENTILE", "QUARTILE", "PERCENTRANK", "RANK", "FORECAST", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "PMT", "IPMT", "PPMT", "PV", "FV", "NPER", "NPV", "RATE", "IRR", "XIRR", "XNPV", "SLN", "SYD", "DDB", "MIRR", "CUMIPMT", "CUMPRINC", "GETPIVOTDATA", "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH", "XMATCH", "CONCAT", "CONCATENATE", "TEXT", "TEXTJOIN", "TEXTBEFORE", "TEXTAFTER", "FORMULATEXT", "LEFT", "RIGHT", "MID", "LEN", "TRIM", "UPPER", "LOWER", "PROPER", "SUBSTITUTE", "FIND", "SEARCH", "VALUE", "EXACT", "REPT", "ABS", "SIGN", "ROUND", "ROUNDUP", "ROUNDDOWN", "MROUND", "TRUNC", "INT", "CEILING.MATH", "FLOOR.MATH", "CEILING", "FLOOR", "EVEN", "ODD", "FACT", "COMBIN", "GCD", "LCM", "POWER", "SQRT", "LN", "LOG", "LOG10", "EXP", "PI", "RADIANS", "DEGREES", "MOD", "ROW", "COLUMN", "ROWS", "COLUMNS", "OFFSET", "RANDBETWEEN", "DATE", "TIME", "DATEVALUE", "TIMEVALUE", "TODAY", "NOW", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "DATEDIF", "YEARFRAC", "EDATE", "EOMONTH", "DAYS", "DAYS360", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM", "NETWORKDAYS", "NETWORKDAYS.INTL", "WORKDAY", "WORKDAY.INTL", "IF", "IFS", "SWITCH", "CHOOSE", "ISBLANK", "ISNUMBER", "ISLOGICAL", "TRUE", "FALSE", "NA", "ISTEXT", "ISERROR", "ISERR", "ISNA", "ISFORMULA", "AND", "OR", "NOT", "IFERROR", "IFNA", "LOOKUP", "ADDRESS", "INDIRECT", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "NORMDIST", "NORMINV", "NORMSDIST", "NORMSINV", "TDIST", "TINV", "CHIDIST", "CHIINV", "CLEAN", "T", "UNICODE", "UNICHAR", "NUMBERVALUE", "EFFECT", "NOMINAL", "RRI", "PDURATION", "FVSCHEDULE", "REPLACE", "DB", "VDB", "FISHER", "FISHERINV", "PHI", "GAUSS", "STANDARDIZE", "N", "TYPE", "ERROR.TYPE", "ISEVEN", "ISODD", "ISNONTEXT", "DOLLARDE", "DOLLARFR", "ISPMT", "RAND", "CHAR", "CODE", "ISOMITTED", "XOR", "PEARSON", "STEYX", "ISREF", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "COUPNCD", "COUPPCD", "COUPNUM", "DISC", "INTRATE", "RECEIVED", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE", "BINOM.DIST", "BINOMDIST", "POISSON.DIST", "POISSON", "EXPON.DIST", "EXPONDIST", "LOGNORM.DIST", "LOGNORMDIST", "LOGNORM.INV", "LOGINV", "SHEET", "SHEETS", "PRICEDISC", "YIELDDISC", "PRICEMAT", "YIELDMAT", "BETA.DIST", "BETA.INV", "BETADIST", "BETAINV", "GAMMA.DIST", "GAMMA.INV", "GAMMADIST", "GAMMAINV", "BIN2DEC", "BIN2HEX", "BIN2OCT", "DEC2BIN", "DEC2HEX", "DEC2OCT", "HEX2BIN", "HEX2DEC", "HEX2OCT", "OCT2BIN", "OCT2DEC", "OCT2HEX", "BITAND", "BITOR", "BITXOR", "BITLSHIFT", "BITRSHIFT", "WEIBULL.DIST", "WEIBULL", "SIN", "COS", "TAN", "ASIN", "ACOS", "ATAN", "ATAN2", "COT", "SEC", "CSC", "ACOT", "SINH", "COSH", "TANH", "ASINH", "ACOSH", "ATANH", "COTH", "SECH", "CSCH", "ACOTH", "CONFIDENCE", "CONFIDENCE.NORM", "CONFIDENCE.T", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "FDIST", "FINV", "AGGREGATE", "QUOTIENT", "FACTDOUBLE", "SQRTPI", "CEILING.PRECISE", "FLOOR.PRECISE", "ISO.CEILING", "ERF", "ERF.PRECISE", "ERFC", "ERFC.PRECISE", "DELTA", "GESTEP", "AREAS", "HYPERLINK", "PRICE", "YIELD", "DURATION", "MDURATION", "DSUM", "DAVERAGE", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP", "COMPLEX", "IMABS", "IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMDIV", "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMPOWER", "IMPRODUCT", "IMREAL", "IMSEC", "IMSECH", "IMSIN", "IMSINH", "IMSQRT", "IMSUB", "IMSUM", "IMTAN", "CONVERT", "BESSELI", "BESSELJ", "BESSELK", "BESSELY", "KURT", "SKEW", "SKEW.P", "STDEVA", "STDEVPA", "VARA", "VARPA", "TRIMMEAN", "PERMUT", "PERMUTATIONA", "BINOM.DIST.RANGE", "BINOM.INV", "CRITBINOM", "HYPGEOM.DIST", "HYPGEOMDIST", "NEGBINOM.DIST", "NEGBINOMDIST", "CHISQ.TEST", "CHITEST", "F.TEST", "FTEST", "T.TEST", "TTEST", "Z.TEST", "ZTEST", "ROMAN", "ARABIC", "BASE", "DECIMAL", "COMBINA", "MULTINOMIAL", "SERIESSUM", "PERCENTOF", "FIXED", "DOLLAR", "USDOLLAR", "BAHTTEXT", "VALUETOTEXT", "ARRAYTOTEXT", "ASC", "DBCS", "JIS", "LENB", "LEFTB", "RIGHTB", "MIDB", "FINDB", "SEARCHB", "REPLACEB", "ACCRINT", "ACCRINTM", "AMORDEGRC", "AMORLINC", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD", "MDETERM" };
        private static readonly string[] ArrayFunctions = { "SEQUENCE", "FILTER", "SORT", "UNIQUE", "SORTBY", "TRANSPOSE", "MMULT", "VSTACK", "HSTACK", "TEXTSPLIT", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "LET", "LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND", "RANDARRAY", "FREQUENCY", "MODE.MULT", "TRIMRANGE", "GAMMA", "GAMMALN", "GAMMALN.PRECISE", "LINEST", "LOGEST", "TREND", "GROWTH", "MINVERSE", "MUNIT", "GROUPBY", "PIVOTBY" };
        private static readonly string[] AllFunctions = Functions.Concat(ArrayFunctions).ToArray();
        private static readonly HashSet<string> FunctionSet = new HashSet<string>(AllFunctions, StringComparer.OrdinalIgnoreCase);
        private static readonly string[] Operators = { "+", "-", "*", "/", "^", "%", "&", ">", "<", ">=", "<=", "=", "<>" };
        private static readonly string[] OperandKinds = { "number literal", "text literal", "same-sheet A1 cell reference", "same-sheet A1 range for function arguments", "cross-sheet A1 cell/range reference", "whole-column and whole-row reference", "A1-backed named range reference", "named numeric/text/Boolean/error constants and bounded aliases", "named scalar, array and reference-valued expressions", "rectangular literal array", "simple table structured reference", "same-sheet numeric/text comparison for IF/IFS/SWITCH/AND/OR/NOT", "bounded dependency depth and circular-reference graph diagnostics" };

        private ExcelFormulaCapabilities() {
        }

        /// <summary>Current OfficeIMO.Excel formula capability model.</summary>
        public static ExcelFormulaCapabilities Current { get; } = new ExcelFormulaCapabilities();

        internal static bool IsBuiltInFunction(string name) {
            return FunctionSet.Contains(name);
        }

        private static readonly Dictionary<string, (string Name, bool IsText)> CanonicalFunctions =
            AllFunctions.ToDictionary(name => name, name => (name, IsTextFunction(name)), StringComparer.OrdinalIgnoreCase);

        /// <summary>Resolves the canonical name and registration metadata together when the parser reads a call.</summary>
        internal static string ToCanonicalFunctionName(string name, out bool builtIn, out bool textFunction) {
            builtIn = CanonicalFunctions.TryGetValue(name, out var function);
            textFunction = function.IsText;
            return builtIn ? function.Name : name.ToUpperInvariant();
        }

        private static bool IsTextFunction(string function) => function is
            "FORMULATEXT" or "CONCAT" or "CONCATENATE" or "TEXTJOIN" or "TEXT" or "TEXTBEFORE" or "TEXTAFTER" or
            "LEFT" or "RIGHT" or "MID" or "LEN" or "TRIM" or "UPPER" or "LOWER" or "PROPER" or "SUBSTITUTE" or
            "FIND" or "SEARCH" or "REPLACE" or "VALUE" or "EXACT" or "REPT" or "CHAR" or "CODE" or
            "CLEAN" or "T" or "UNICODE" or "UNICHAR" or "NUMBERVALUE";

        internal static bool IsArrayFunction(string name) => ArrayFunctions.Contains(name, StringComparer.OrdinalIgnoreCase);
        internal static IReadOnlyList<string> ArrayFunctionNames => ArrayFunctions;

        /// <summary>Supported functions, including fixed-range array functions. Individual argument and result restrictions apply.</summary>
        public IReadOnlyList<string> SupportedFunctions => AllFunctions;

        /// <summary>Supported binary arithmetic operators.</summary>
        public IReadOnlyList<string> SupportedOperators => Operators;

        /// <summary>Supported operand kinds.</summary>
        public IReadOnlyList<string> SupportedOperandKinds => OperandKinds;

        /// <summary>Maximum formula length accepted by the lightweight evaluator.</summary>
        public int MaxFormulaLength => 8192;

        /// <summary>Short human-readable summary of the current evaluator scope.</summary>
        public string Summary => "Supports SEQUENCE/FILTER/SORT/UNIQUE over fixed and dynamic array ranges, with numeric, ASCII-letter text, Boolean, and blank SORT keys, 100,000-cell array results, and 32 array-expression levels; empty results use rich-value #CALC! caches and owned dynamic spills can resize. Supports scalar expression precedence, parentheses, unary signs, percentages, powers, arithmetic, text concatenation and comparisons plus SUM/AVERAGE/AVERAGEA/MIN/MINA/MAX/MAXA/COUNT/COUNTA/COUNTBLANK/SUBTOTAL/COUNTIF/SUMIF/AVERAGEIF/COUNTIFS/SUMIFS/AVERAGEIFS/MINIFS/MAXIFS/PRODUCT/MEDIAN/LARGE/SMALL/SUMSQ/SUMPRODUCT, bounded MODE.SNGL/MODE/GEOMEAN/HARMEAN/AVEDEV/DEVSQ/SUMXMY2/SUMX2MY2/SUMX2PY2/STDEV.S/STDEV.P/VAR.S/VAR.P/PERCENTILE.INC/PERCENTILE.EXC/QUARTILE.INC/QUARTILE.EXC/PERCENTRANK.INC/PERCENTRANK.EXC/RANK.EQ/RANK.AVG/COVAR/COVARIANCE.P/COVARIANCE.S/CORREL/SLOPE/INTERCEPT/RSQ/FORECAST.LINEAR statistical report formulas, bounded PMT/IPMT/PPMT/PV/FV/NPER/NPV/RATE/IRR/XIRR/XNPV financial report formulas, GETPIVOTDATA over saved ungrouped, number-grouped and date-grouped pivot views with hierarchical row/column fields and multiple measures, exact-match VLOOKUP/HLOOKUP/INDEX/MATCH/XMATCH returning numeric or text values where applicable, XLOOKUP if-not-found fallbacks plus forward/reverse exact and bounded next-smaller/next-larger numeric search, MATCH/XMATCH bounded exact and next-smaller/next-larger numeric positions, CONCAT/CONCATENATE/TEXT/TEXTJOIN/TEXTBEFORE/TEXTAFTER/FORMULATEXT/LEFT/RIGHT/MID/LEN/TRIM/UPPER/LOWER/PROPER/SUBSTITUTE/FIND/SEARCH/VALUE/EXACT/REPT text helpers, bounded TEXT number/date/time formats for report labels, ABS/SIGN/ROUND/ROUNDUP/ROUNDDOWN/MROUND/TRUNC/INT/CEILING.MATH/FLOOR.MATH/CEILING/FLOOR/EVEN/ODD/FACT/COMBIN/POWER/SQRT/LN/LOG/LOG10/EXP/PI/RADIANS/DEGREES/MOD, GCD/LCM over numeric and invariant numeric-text operands and blank references with a shared 100,000-cell budget, at most 255 arguments and operands through 2^53-1; LCM returns #NUM! above that result bound, ROW/COLUMN/ROWS/COLUMNS reference-shape helpers, OFFSET scalar and range arguments within worksheet bounds and 32 reference levels (no spills or implicit intersection), PROB over finite numeric vectors sharing a 100,000-cell budget, RANDBETWEEN over nonempty integer intersections of finite bounds through ±(2^53-1), DATE/TIME/DATEVALUE/TIMEVALUE/TODAY/NOW/YEAR/MONTH/DAY/HOUR/MINUTE/SECOND/DATEDIF/YEARFRAC/EDATE/EOMONTH/DAYS/DAYS360/WEEKDAY/WEEKNUM/ISOWEEKNUM/NETWORKDAYS/WORKDAY/WORKDAY.INTL, IF/IFS/SWITCH/CHOOSE with numeric/text comparison or selector branches, ISBLANK/ISNUMBER/ISLOGICAL/ISTEXT/ISERROR/ISERR/ISNA/ISFORMULA report guards, TRUE/FALSE Boolean values and NA error values, AND/OR/NOT comparisons, and IFERROR/IFNA fallbacks returning numbers or text over numbers, text literals, A1 cells, A1 ranges, A1-backed named ranges, named constants and bounded aliases, simple table structured references, cross-sheet references, and nested formulas. Inspection reports direct A1 dependencies, formula-to-formula edges, maximum dependency depth, circular-reference groups, and dependency issues for preflight diagnostics.";
    }
}
