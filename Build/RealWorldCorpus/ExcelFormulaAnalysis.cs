using System.Text.RegularExpressions;
using OfficeIMO.Excel;

namespace OfficeIMO.RealWorldCorpus;

/// <summary>What one formula says about itself: enough to decide whether it is testable and to group failures.</summary>
internal sealed class ExcelFormulaFacts {
    internal string Text { get; init; } = string.Empty;
    internal string[] Functions { get; init; } = Array.Empty<string>();
    internal string? NotTestableReason { get; init; }
    internal string[] Features { get; init; } = Array.Empty<string>();
    internal HashSet<(string Sheet, ExcelCellArea Area)> Dependencies { get; } = new();
    /// <summary>Sheets on which INDIRECT, OFFSET or a name reads cells the file does not tell; an empty name is any sheet.</summary>
    internal IReadOnlyCollection<string> UnresolvedSheets { get; init; } = Array.Empty<string>();
}

/// <summary>
/// Decides which saved results can be reproduced from the workbook alone, and follows failures through the formulas that
/// read them. Formula text and direct dependencies come from OfficeIMO's formula inspection whichever engine is measured,
/// so every engine is measured on the same testable set.
/// </summary>
internal sealed partial class ExcelFormulaAnalysis {
    internal const string NoSavedValue = "no-saved-value";
    internal const string VolatileFunction = "volatile-function";
    internal const string ExternalWorkbook = "external-workbook";
    internal const string ExternalData = "external-data-function";
    internal const string UserFunction = "macro-or-add-in-function";
    internal const string IterativeCircular = "iterative-circular-reference";
    internal const string NewerFunction = "function-newer-than-saving-excel";
    internal const string RichValue = "rich-value-error";
    internal const string UnresolvedReference = "reference-that-may-reach-excluded-cell";
    internal const string DependentPrefix = "depends-on-";
    private const int MaxEdges = 40_000_000;

    private readonly IReadOnlyList<ExcelSavedFormula> _formulas;
    private readonly List<int>[] _dependents;
    private readonly List<int>[] _precedents;

    internal ExcelFormulaAnalysis(ExcelSavedWorkbook workbook, IReadOnlyDictionary<(string Sheet, int Row, int Column), ExcelFormulaFacts> facts) {
        _formulas = workbook.Formulas;
        Facts = new ExcelFormulaFacts?[_formulas.Count];
        Reasons = new string?[_formulas.Count];
        _dependents = new List<int>[_formulas.Count];
        _precedents = new List<int>[_formulas.Count];
        for (int index = 0; index < _formulas.Count; index++) {
            ExcelSavedFormula formula = _formulas[index];
            Facts[index] = facts.TryGetValue((SheetKey(formula.Sheet), formula.Row, formula.Column), out ExcelFormulaFacts? found) ? found : null;
            _dependents[index] = new List<int>();
            _precedents[index] = new List<int>();
        }
        Link(workbook.Members);
        Depths = MeasureDepths(out HashSet<int> circular);
        for (int index = 0; index < _formulas.Count; index++) {
            Reasons[index] = workbook.NotTestableReason
                ?? (_formulas[index].HasRichValue && _formulas[index].Value.Kind == ExcelFormulaValueKind.Error ? RichValue : null)
                ?? (_formulas[index].Value is { Kind: ExcelFormulaValueKind.Error, Text: "#NAME?" } && Facts[index]?.Text.Contains("_xlfn.", StringComparison.OrdinalIgnoreCase) == true ? NewerFunction : null)
                ?? (Facts[index] is { } inspected ? inspected.NotTestableReason : _formulas[index].NotTestableTokens)
                ?? (workbook.Iterates && circular.Contains(index) ? IterativeCircular : null);
        }
        if (workbook.NotTestableReason != null) return;
        SpreadToDependents();
        // A missing saved value alone says nothing about the formulas that read the cell, so it is set after the others spread:
        // what reads a clock cell without a saved value still depends on the clock.
        for (int index = 0; index < _formulas.Count; index++) if (_formulas[index].Value.Kind == ExcelFormulaValueKind.None) Reasons[index] = NoSavedValue;
    }

    internal ExcelFormulaFacts?[] Facts { get; }
    /// <summary>Why each formula is not testable; null when it is.</summary>
    internal string?[] Reasons { get; }
    /// <summary>Formulas in the longest chain that ends in each formula, itself included.</summary>
    internal int[] Depths { get; }
    internal bool Truncated { get; private set; }

    /// <summary>
    /// For each failed formula, the failed formula its failure starts from: itself when everything it reads directly was
    /// right, otherwise the start of the first failed formula it reads. -1 where nothing failed.
    /// </summary>
    internal int[] FindRoots(bool[] failed) {
        var roots = new int[_formulas.Count];
        Array.Fill(roots, -1);
        for (int start = 0; start < roots.Length; start++) {
            if (!failed[start] || roots[start] >= 0) continue;
            var path = new List<int>();
            var seen = new HashSet<int>();
            int current = start, root;
            while (true) {
                path.Add(current);
                seen.Add(current);
                int next = -1;
                foreach (int precedent in _precedents[current]) {
                    if (failed[precedent] && precedent != current) { next = precedent; break; }
                }
                if (next < 0 || seen.Contains(next)) { root = next < 0 ? current : next; break; }
                if (roots[next] >= 0) { root = roots[next]; break; }
                current = next;
            }
            foreach (int index in path) roots[index] = root;
        }
        return roots;
    }

    /// <summary>Sheet names compare without case, and without outer spaces, which not every engine keeps.</summary>
    internal static string SheetKey(string name) => name.Trim().ToUpperInvariant();

    private void Link(List<ExcelSavedMember> members) {
        var bySheet = new Dictionary<string, SortedList<int, List<(int Row, int Index)>>>(StringComparer.OrdinalIgnoreCase);
        for (int index = 0; index < _formulas.Count; index++) {
            ExcelSavedFormula formula = _formulas[index];
            if (!bySheet.TryGetValue(SheetKey(formula.Sheet), out var columns)) bySheet.Add(SheetKey(formula.Sheet), columns = new());
            if (!columns.TryGetValue(formula.Column, out var rows)) columns.Add(formula.Column, rows = new());
            rows.Add((formula.Row, index));
        }
        // A cell that an array formula or data table fills stands for that formula.
        var owners = members.Count == 0 ? null : new Dictionary<(string, int, int), int>();
        for (int index = 0; owners != null && index < _formulas.Count; index++) owners.TryAdd((SheetKey(_formulas[index].Sheet), _formulas[index].Row, _formulas[index].Column), index);
        foreach (ExcelSavedMember member in members) {
            if (!owners!.TryGetValue((SheetKey(member.Sheet), member.OwnerRow, member.OwnerColumn), out int owner)) continue;
            var columns = bySheet[SheetKey(member.Sheet)];
            if (!columns.TryGetValue(member.Column, out var rows)) columns.Add(member.Column, rows = new());
            rows.Add((member.Row, owner));
        }
        foreach (List<(int Row, int Index)> rows in bySheet.Values.SelectMany(columns => columns.Values)) rows.Sort();

        // Many cells of one array are still one precedent.
        var linkedBy = new int[_formulas.Count];
        int edges = 0, read = 0;
        for (int index = 0; index < _formulas.Count; index++) {
            string own = SheetKey(_formulas[index].Sheet);
            foreach ((string sheet, ExcelCellArea area) in (Facts[index]?.Dependencies ?? Enumerable.Empty<(string, ExcelCellArea)>()).Concat(_formulas[index].DataTableReads.Select(area => (own, area)))) {
                if (!bySheet.TryGetValue(sheet, out var columns)) continue;
                read++;
                for (int next = FirstAtOrAfter(columns.Keys, area.Left); next < columns.Count && columns.Keys[next] <= area.Right; next++) {
                    List<(int Row, int Index)> rows = columns.Values[next];
                    int position = rows.BinarySearch((area.Top, -1));
                    for (position = position < 0 ? ~position : position; position < rows.Count && rows[position].Row <= area.Bottom; position++) {
                        int precedent = rows[position].Index;
                        if (linkedBy[precedent] == read) continue;
                        linkedBy[precedent] = read;
                        if (++edges > MaxEdges) { Truncated = true; return; }
                        _precedents[index].Add(precedent);
                        _dependents[precedent].Add(index);
                    }
                }
            }
        }
    }

    private static int FirstAtOrAfter(IList<int> columns, int column) {
        int low = 0, high = columns.Count;
        while (low < high) {
            int middle = (low + high) / 2;
            if (columns[middle] < column) low = middle + 1;
            else high = middle;
        }
        return low;
    }

    private int[] MeasureDepths(out HashSet<int> circular) {
        var depths = new int[_formulas.Count];
        var waiting = new int[_formulas.Count];
        var ready = new Queue<int>();
        for (int index = 0; index < waiting.Length; index++) {
            waiting[index] = _precedents[index].Count;
            depths[index] = 1;
            if (waiting[index] == 0) ready.Enqueue(index);
        }
        int resolved = 0;
        while (ready.TryDequeue(out int index)) {
            resolved++;
            foreach (int dependent in _dependents[index]) {
                depths[dependent] = Math.Max(depths[dependent], depths[index] + 1);
                if (--waiting[dependent] == 0) ready.Enqueue(dependent);
            }
        }
        // What is left either sits on a cycle or reads one. Trimming from the other end leaves the cycles and what joins them.
        circular = new HashSet<int>();
        if (resolved == waiting.Length) return depths;
        for (int index = 0; index < waiting.Length; index++) if (waiting[index] > 0) circular.Add(index);
        var remaining = circular.ToDictionary(index => index, index => _dependents[index].Count);
        foreach (int index in circular) foreach (int dependent in _dependents[index]) if (waiting[dependent] == 0) remaining[index]--;
        foreach (int index in remaining.Where(item => item.Value == 0).Select(item => item.Key)) ready.Enqueue(index);
        while (ready.TryDequeue(out int index)) {
            circular.Remove(index);
            foreach (int precedent in _precedents[index]) if (remaining.ContainsKey(precedent) && --remaining[precedent] == 0) ready.Enqueue(precedent);
        }
        return depths;
    }

    private void SpreadToDependents() {
        var pending = new Queue<int>();
        // Formulas that read cells the file does not tell wait for an excluded cell on a sheet they may read.
        var unresolved = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        for (int index = 0; index < Reasons.Length; index++) {
            if (Reasons[index] != null) pending.Enqueue(index);
            foreach (string sheet in Facts[index]?.UnresolvedSheets ?? Array.Empty<string>()) {
                if (!unresolved.TryGetValue(sheet, out List<int>? waiting)) unresolved.Add(sheet, waiting = new List<int>());
                waiting.Add(index);
            }
        }
        while (pending.TryDequeue(out int index)) {
            string reason = Reasons[index]!;
            foreach (int dependent in _dependents[index]) Exclude(dependent, reason.StartsWith(DependentPrefix, StringComparison.Ordinal) ? reason : DependentPrefix + reason);
            if (unresolved.Count == 0) continue;
            foreach (string sheet in new[] { ExcelFormulaReads.AnySheet, SheetKey(_formulas[index].Sheet) }) {
                if (unresolved.Remove(sheet, out List<int>? waiting)) foreach (int reader in waiting) Exclude(reader, UnresolvedReference);
            }
        }

        void Exclude(int index, string reason) {
            if (Reasons[index] != null) return;
            Reasons[index] = reason;
            pending.Enqueue(index);
        }
    }

    /// <summary>Reads every formula's text and direct dependencies through OfficeIMO.</summary>
    internal static Dictionary<(string Sheet, int Row, int Column), ExcelFormulaFacts> ReadFacts(ExcelDocument document) {
        var reader = new ExcelFormulaReader(document);
        var supported = new HashSet<string>(ExcelFormulaCapabilities.Current.SupportedFunctions, StringComparer.OrdinalIgnoreCase);

        var facts = new Dictionary<(string, int, int), ExcelFormulaFacts>();
        foreach (ExcelSheet sheet in document.Sheets) {
            string scope = SheetKey(sheet.Name);
            foreach (ExcelFormulaCellInfo cell in sheet.GetFormulaCells(evaluateSupport: false)) {
                if (!ExcelCellArea.TryParse(cell.CellReference, out ExcelCellArea position)) continue;
                string searchable = StringLiteral().Replace(cell.Formula, "\"\"");
                string[] functions = cell.Functions.Select(ExcelFormulaFunctions.Normalize).Distinct(StringComparer.Ordinal).ToArray();
                ExcelFormulaReads reads = reader.Read(cell.Formula, sheet.Name, position.Top, position.Left);
                var entry = new ExcelFormulaFacts {
                    Text = cell.Formula,
                    Functions = functions,
                    NotTestableReason = reads.Reason,
                    UnresolvedSheets = reads.Unresolved,
                    Features = Features(searchable, cell, functions, supported)
                };
                foreach (string dependency in cell.Dependencies) {
                    int separator = dependency.LastIndexOf('!');
                    string target = separator < 0 ? sheet.Name : dependency[..separator].Trim('\'').Replace("''", "'");
                    if (ExcelCellArea.TryParse(dependency[(separator + 1)..], out ExcelCellArea area)) entry.Dependencies.Add((SheetKey(target), area));
                }
                entry.Dependencies.ExceptWith(reads.NotRead);
                entry.Dependencies.UnionWith(reads.Areas);
                facts[(scope, position.Top, position.Left)] = entry;
            }
        }
        return facts;
    }

    internal static string? ReasonFor(IReadOnlyCollection<string> functions) =>
        functions.Any(ExcelFormulaFunctions.Volatile.Contains) ? VolatileFunction
        : functions.Any(ExcelFormulaFunctions.ExternalData.Contains) ? ExternalData
        : functions.Any(function => !ExcelFormulaFunctions.IsDocumented(function)) ? UserFunction : null;

    private static string[] Features(string searchable, ExcelFormulaCellInfo cell, string[] functions, HashSet<string> supported) {
        var features = new List<string>();
        if (functions.Any(function => ExcelFormulaFunctions.IsDocumented(function) && !supported.Contains(function))) features.Add("unsupported-function");
        // Table column names can look like references, such as [7:00 AM].
        if (WholeColumnOrRow().IsMatch(BracketedName().Replace(searchable, "[]"))) features.Add("whole-column-or-row");
        if (SheetSpan().IsMatch(searchable)) features.Add("sheet-span");
        if (searchable.Contains('[')) features.Add("structured-reference");
        if (searchable.Contains('{')) features.Add("array-constant");
        if (searchable.Contains("#REF!", StringComparison.OrdinalIgnoreCase)) features.Add("ref-error-literal");
        if (cell.Array != null) features.Add("array-formula");
        return features.ToArray();
    }

    [GeneratedRegex("\"(?:[^\"]|\"\")*\"")]
    private static partial Regex StringLiteral();

    [GeneratedRegex(@"\[[^\[\]]*\]")]
    private static partial Regex BracketedName();

    [GeneratedRegex(@"(?<![\p{L}\p{N}_$.])(?:\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[0-9]{1,7}:\$?[0-9]{1,7})(?![\p{L}\p{N}_(.])")]
    private static partial Regex WholeColumnOrRow();

    [GeneratedRegex(@"(?:'[^'\[\]]+:[^']+'|[\p{L}_][\p{L}\p{N}_.]*:[\p{L}_][\p{L}\p{N}_.]*)!")]
    private static partial Regex SheetSpan();
}
