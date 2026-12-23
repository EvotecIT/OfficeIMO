using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private readonly struct FormulaDependencyAlias {
            internal FormulaDependencyAlias(string text, bool allowStructuredSuffix) {
                Text = text;
                AllowStructuredSuffix = allowStructuredSuffix;
            }

            internal string Text { get; }
            internal bool AllowStructuredSuffix { get; }
        }

        private readonly struct FormulaDependencyAliasMatch {
            internal FormulaDependencyAliasMatch(int index, FormulaDependencyAlias alias) {
                Index = index;
                Alias = alias;
            }

            internal int Index { get; }
            internal FormulaDependencyAlias Alias { get; }
        }

        private sealed class FormulaDependencyAliasCatalog {
            private sealed class TrieNode {
                internal Dictionary<char, TrieNode> Children { get; } = new Dictionary<char, TrieNode>();
                internal List<FormulaDependencyAlias> Aliases { get; } = new List<FormulaDependencyAlias>();
            }

            private readonly TrieNode _root = new TrieNode();

            internal FormulaDependencyAliasCatalog(IEnumerable<FormulaDependencyAlias> aliases) {
                foreach (FormulaDependencyAlias alias in aliases) {
                    TrieNode node = _root;
                    foreach (char character in alias.Text) {
                        char key = char.ToUpperInvariant(character);
                        if (!node.Children.TryGetValue(key, out TrieNode? child)) {
                            child = new TrieNode();
                            node.Children.Add(key, child);
                        }

                        node = child;
                    }

                    node.Aliases.Add(alias);
                }
            }

            internal IEnumerable<FormulaDependencyAliasMatch> FindMatches(string formula) {
                for (int start = 0; start < formula.Length; start++) {
                    TrieNode node = _root;
                    for (int position = start; position < formula.Length; position++) {
                        if (!node.Children.TryGetValue(char.ToUpperInvariant(formula[position]), out TrieNode? child)) {
                            break;
                        }

                        node = child;
                        foreach (FormulaDependencyAlias alias in node.Aliases) {
                            yield return new FormulaDependencyAliasMatch(start, alias);
                        }
                    }
                }
            }
        }

        private sealed class FormulaDependencyInspectionContext {
            private readonly Dictionary<string, IReadOnlyList<ExcelFormulaCell>> _formulaCells =
                new Dictionary<string, IReadOnlyList<ExcelFormulaCell>>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, IReadOnlyDictionary<uint, SharedFormulaDefinition>> _sharedFormulaDefinitions =
                new Dictionary<string, IReadOnlyDictionary<uint, SharedFormulaDefinition>>(StringComparer.OrdinalIgnoreCase);

            internal FormulaDependencyInspectionContext(
                ExcelSheet sourceSheet,
                IReadOnlyList<ExcelFormulaCell> sourceFormulaCells,
                IReadOnlyDictionary<uint, SharedFormulaDefinition> sourceSharedFormulaDefinitions) {
                _formulaCells.Add(sourceSheet.Name, sourceFormulaCells);
                _sharedFormulaDefinitions.Add(sourceSheet.Name, sourceSharedFormulaDefinitions);
            }

            private readonly Dictionary<string, FormulaDependencyCellIndex> _cellIndexes = new(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// The formula cells of a range that a formula reading them should report, leaving out the reading cell
            /// itself. Each cell is checked once for the whole inspection, however many formulas read it.
            /// </summary>
            internal IReadOnlyList<(int Row, int Column, FormulaDependencyProblem Problem)> FindProblems(
                ExcelSheet sheet, int r1, int c1, int r2, int c2, string? readingCell) {
                if (!_cellIndexes.TryGetValue(sheet.Name, out FormulaDependencyCellIndex? index)) {
                    index = new FormulaDependencyCellIndex(GetFormulaCells(sheet));
                    _cellIndexes.Add(sheet.Name, index);
                }
                int readingRow = 0, readingColumn = 0;
                if (readingCell != null) TryParseCellReference(readingCell, out readingRow, out readingColumn);
                return index.FindProblems(r1, c1, r2, c2, readingRow, readingColumn, cell => {
                    FormulaDependencyProblem problem = cell.HasValue ? FormulaDependencyProblem.None : FormulaDependencyProblem.MissingValue;
                    if (!sheet.TryEvaluateFormulaCellValue(cell, out _, GetSharedFormulaDefinitions(sheet))) problem |= FormulaDependencyProblem.Unsupported;
                    return problem;
                });
            }

            internal IReadOnlyList<ExcelFormulaCell> GetFormulaCells(ExcelSheet sheet) {
                if (!_formulaCells.TryGetValue(sheet.Name, out IReadOnlyList<ExcelFormulaCell>? cells)) {
                    cells = sheet.EnumerateFormulaCells().ToList();
                    _formulaCells.Add(sheet.Name, cells);
                }

                return cells;
            }

            internal IReadOnlyDictionary<uint, SharedFormulaDefinition> GetSharedFormulaDefinitions(ExcelSheet sheet) {
                if (!_sharedFormulaDefinitions.TryGetValue(
                    sheet.Name,
                    out IReadOnlyDictionary<uint, SharedFormulaDefinition>? definitions)) {
                    definitions = sheet.BuildSharedFormulaDefinitions();
                    _sharedFormulaDefinitions.Add(sheet.Name, definitions);
                }

                return definitions;
            }
        }

        [Flags]
        private enum FormulaDependencyProblem : byte {
            None = 0,
            MissingValue = 1,
            Unsupported = 2
        }

        /// <summary>A sheet's formula cells by column and row, with the problems found in the cells checked so far.</summary>
        private sealed class FormulaDependencyCellIndex {
            private static readonly IReadOnlyList<(int Row, int Column, FormulaDependencyProblem Problem)> s_none =
                Array.Empty<(int Row, int Column, FormulaDependencyProblem Problem)>();
            private readonly SortedDictionary<int, FormulaColumn> _columns = new();

            internal FormulaDependencyCellIndex(IReadOnlyList<ExcelFormulaCell> cells) {
                foreach (ExcelFormulaCell cell in cells) {
                    string? reference = NormalizeFormulaCellReference(cell.Reference);
                    if (reference == null || !TryParseCellReference(reference, out int row, out int column)) continue;
                    if (!_columns.TryGetValue(column, out FormulaColumn? entry)) _columns.Add(column, entry = new FormulaColumn());
                    entry.Cells.Add(new FormulaColumnCell { Row = row, Cell = cell });
                }
                foreach (FormulaColumn column in _columns.Values) {
                    column.Cells.Sort((left, right) => left.Row.CompareTo(right.Row));
                    column.Unchecked = column.Cells.Count;
                }
            }

            internal IReadOnlyList<(int Row, int Column, FormulaDependencyProblem Problem)> FindProblems(
                int r1, int c1, int r2, int c2, int readingRow, int readingColumn, Func<ExcelFormulaCell, FormulaDependencyProblem> check) {
                List<(int Row, int Column, FormulaDependencyProblem Problem)>? problems = null;
                if (c1 == c2) {
                    if (_columns.TryGetValue(c1, out FormulaColumn? only)) Collect(c1, only);
                } else {
                    foreach (KeyValuePair<int, FormulaColumn> column in _columns) {
                        if (column.Key > c2) break;
                        if (column.Key >= c1) Collect(column.Key, column.Value);
                    }
                }
                return problems ?? s_none;

                void Collect(int columnIndex, FormulaColumn column) {
                    // Once every cell of the column was checked, only the cells with a problem are read again.
                    List<FormulaColumnCell> cells = column.Unchecked == 0
                        ? column.Problems ??= column.Cells.FindAll(cell => cell.Problem != FormulaDependencyProblem.None) : column.Cells;
                    for (int index = FirstAtOrAfter(cells, r1); index < cells.Count && cells[index].Row <= r2; index++) {
                        FormulaColumnCell cell = cells[index];
                        if (cell.Row == readingRow && columnIndex == readingColumn) continue;
                        if (!cell.Checked) {
                            cell.Problem = check(cell.Cell);
                            cell.Checked = true;
                            column.Unchecked--;
                        }
                        if (cell.Problem != FormulaDependencyProblem.None) (problems ??= new()).Add((cell.Row, columnIndex, cell.Problem));
                    }
                }
            }

            private static int FirstAtOrAfter(List<FormulaColumnCell> cells, int row) {
                int low = 0, high = cells.Count;
                while (low < high) {
                    int middle = low + (high - low) / 2;
                    if (cells[middle].Row < row) low = middle + 1; else high = middle;
                }
                return low;
            }

            private sealed class FormulaColumn {
                internal List<FormulaColumnCell> Cells { get; } = new();
                internal List<FormulaColumnCell>? Problems { get; set; }
                internal int Unchecked { get; set; }
            }

            private sealed class FormulaColumnCell {
                internal int Row { get; init; }
                internal ExcelFormulaCell Cell { get; init; }
                internal bool Checked { get; set; }
                internal FormulaDependencyProblem Problem { get; set; }
            }
        }

        private string GetUnsupportedFormulaReason(string formula) {
            if (string.IsNullOrWhiteSpace(formula)) {
                return "Formula is empty.";
            }

            if (formula.Length > MaxSupportedFormulaLength) {
                return $"Formula is longer than {MaxSupportedFormulaLength} characters.";
            }

            if (formula.IndexOf(';') >= 0) {
                    return "Formula uses semicolon argument separators; OfficeIMO's lightweight evaluator expects Open XML comma-separated formulas.";
                }

                if (formula.IndexOf('{') >= 0 || formula.IndexOf('}') >= 0) {
                    return "Formula uses array constants, which OfficeIMO's lightweight evaluator does not currently support.";
                }

                foreach (string arrayFunction in ExcelFormulaCapabilities.ArrayFunctionNames) {
                    if (ContainsFunction(formula, arrayFunction, StringComparison.OrdinalIgnoreCase)) {
                        return $"Array function '{arrayFunction}' requires a matching fixed authored range, supported arguments, and a result within the array limits.";
                    }
                }

                if (ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? supportedFunction)) {
                    string function = supportedFunction!.UpperName;
                    return $"Formula uses supported function '{function}' with arguments OfficeIMO's lightweight evaluator cannot currently evaluate.";
                }

                if (ExcelFormulaExpressionParser.TryParseFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? functionCall)) {
                    string function = functionCall!.UpperName;
                    if (_excelDocument.Calculation.TryGetCustomFunction(function, out _)) {
                        return $"Formula uses registered custom function '{function}' with arguments the custom evaluator cannot currently evaluate.";
                    }

                    return $"Function '{function}' is not supported by OfficeIMO's lightweight evaluator.";
                }

            return "Formula is outside OfficeIMO's lightweight evaluator support.";
        }

        private IReadOnlyList<string> GetFormulaDependencies(
            string? sourceCellReference,
            string formula,
            FormulaDependencyAliasCatalog aliases,
            FormulaDependencyTableCatalog tables) {
            if (string.IsNullOrWhiteSpace(formula) || formula.Length > MaxSupportedFormulaLength) {
                return Array.Empty<string>();
            }

            bool hasSourceCell = TryParseCellReference(
                    sourceCellReference ?? string.Empty,
                    out int parsedSourceRow,
                    out int parsedSourceColumn);
                int? sourceRow = hasSourceCell ? parsedSourceRow : (int?)null;
                string searchableFormula = MaskFormulaStringLiterals(formula);
                int? sourceColumn = hasSourceCell ? parsedSourceColumn : (int?)null;
                string valueDependencyFormula = MaskFormulaReferenceShapeArguments(
                    searchableFormula,
                    sourceRow,
                    sourceColumn,
                    aliases,
                    tables);
                List<FormulaDependencyReferenceMatch> dependencyMatches = GetFormulaDependencyReferenceMatches(
                    searchableFormula,
                    valueDependencyFormula,
                    aliases,
                    tables,
                    sourceRow,
                    sourceColumn);
                var dependencies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                AddFormulaDependencies(searchableFormula, dependencyMatches, sourceRow, dependencies);

            return dependencies
                    .OrderBy(reference => reference, StringComparer.OrdinalIgnoreCase)
                    .ToList();
        }

        private List<FormulaDependencyReferenceMatch> GetFormulaDependencyReferenceMatches(
            string searchableFormula,
            string valueDependencyFormula,
            FormulaDependencyAliasCatalog aliases,
            FormulaDependencyTableCatalog tables,
            int? sourceRow,
            int? sourceColumn) {
            string localReferenceFormula = MaskFormulaNonLocalReferenceSegments(valueDependencyFormula);
            string directReferenceFormula = MaskFormulaStructuredReferenceSegments(localReferenceFormula);
            List<FormulaDependencyReferenceMatch> dependencyMatches = ExcelFormulaReferenceRewriter.FindReferences(directReferenceFormula)
                    .Where(match => IsLocalFormulaReferenceMatch(searchableFormula, match))
                    .Where(match => !IsFormulaDependencyFunctionToken(searchableFormula, match))
                    .Where(match => !string.IsNullOrWhiteSpace(match.Text))
                    .Select(match => new FormulaDependencyReferenceMatch(
                        match.Index,
                        match.Length,
                        match.Text))
                    .ToList();
            IReadOnlyList<FormulaLexicalBinding> lexicalBindings = GetFormulaLexicalBindings(searchableFormula);
            foreach (FormulaDependencyAliasMatch match in aliases.FindMatches(valueDependencyFormula)) {
                AddFormulaAliasDependencyMatch(valueDependencyFormula, match, lexicalBindings, sourceRow, dependencyMatches);
            }
            if (sourceRow.HasValue && sourceColumn.HasValue) {
                AddUnqualifiedTableDependencyMatches(
                    localReferenceFormula,
                    sourceRow.Value,
                    sourceColumn.Value,
                    tables,
                    dependencyMatches);
            }

            return dependencyMatches;
        }

        private FormulaDependencyAliasCatalog GetFormulaDependencyAliases() {
            var aliases = new List<FormulaDependencyAlias>();
            var aliasKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<ExcelFormulaDefinedName> definedNames = ReadFormulaDefinedNames();
            List<string?> sheets = ReadFormulaSheetNames();
            int currentSheetIndex = sheets.FindIndex(sheet => string.Equals(sheet, Name, StringComparison.OrdinalIgnoreCase));
            if (definedNames.Count != 0) {
                foreach (ExcelFormulaDefinedName definedName in definedNames) {
                    string? name = definedName.Name;
                    if (!IsFormulaDefinedNameToken(name ?? string.Empty) || IsBuiltInFormulaDefinedName(name)) {
                        continue;
                    }

                    if (definedName.LocalSheetId is uint localSheetIndex) {
                        if (localSheetIndex >= (uint)sheets.Count) {
                            continue;
                        }

                        if (localSheetIndex == (uint)currentSheetIndex) {
                            AddFormulaDependencyAlias(aliases, aliasKeys, name!, allowStructuredSuffix: false);
                        }

                        if (sheets[(int)localSheetIndex] is string scopedSheetName) {
                            AddFormulaDependencyAlias(aliases, aliasKeys, scopedSheetName + "!" + name, allowStructuredSuffix: false);
                            AddFormulaDependencyAlias(
                                aliases,
                                aliasKeys,
                                "'" + scopedSheetName.Replace("'", "''") + "'!" + name,
                                allowStructuredSuffix: false);
                        }

                        continue;
                    }

                    AddFormulaDependencyAlias(aliases, aliasKeys, name!, allowStructuredSuffix: false);
                }
            }

            foreach (ExcelFormulaTable table in ReadWorkbookFormulaTables()) {
                IEnumerable<string> tableAliases = new[] { table.Name, table.DisplayName }
                    .OfType<string>()
                    .Where(alias => !string.IsNullOrWhiteSpace(alias))
                    .Distinct(StringComparer.OrdinalIgnoreCase);
                foreach (string alias in tableAliases) {
                    AddFormulaDependencyAlias(aliases, aliasKeys, alias, allowStructuredSuffix: true);
                }
            }

            return new FormulaDependencyAliasCatalog(aliases);
        }

        private static void AddFormulaDependencyAlias(
            ICollection<FormulaDependencyAlias> aliases,
            ISet<string> aliasKeys,
            string alias,
            bool allowStructuredSuffix) {
            string key = (allowStructuredSuffix ? "S:" : "N:") + alias;
            if (aliasKeys.Add(key)) {
                aliases.Add(new FormulaDependencyAlias(alias, allowStructuredSuffix));
            }
        }

        private void AddFormulaAliasDependencyMatch(
            string formula,
            FormulaDependencyAliasMatch match,
            IReadOnlyList<FormulaLexicalBinding> lexicalBindings,
            int? sourceRow,
            ICollection<FormulaDependencyReferenceMatch> dependencyMatches) {
            if (!TryGetFormulaAliasReference(formula, match, out string reference)) {
                return;
            }

            bool hasStructuredSuffix = match.Alias.AllowStructuredSuffix
                && reference.Length > match.Alias.Text.Length;
            if ((!hasStructuredSuffix
                    && lexicalBindings.Any(binding => binding.Shadows(match.Alias.Text, match.Index, match.Alias.Text.Length)))
                || !TryResolveFormulaRangeReference(reference, sourceRow, out _, out _, out _, out _, out _)
                    && !TryGetFormulaSheetSpan(reference, out _, out _)) {
                return;
            }

            dependencyMatches.Add(new FormulaDependencyReferenceMatch(match.Index, reference.Length, reference));
        }

        private static bool TryGetFormulaAliasReference(
            string formula,
            FormulaDependencyAliasMatch match,
            out string reference) {
            reference = string.Empty;
            string alias = match.Alias.Text;
            int index = match.Index;
            int end = index + alias.Length;
            bool validStart = index == 0
                || (!IsFormulaAliasIdentifierCharacter(formula[index - 1])
                    && formula[index - 1] != '!'
                    && formula[index - 1] != ']');
            if (!validStart
                || IsInsideFormulaErrorLiteral(formula, index)
                || IsInsideFormulaStructuredReference(formula, index)
                || IsInsideQuotedFormulaSheetQualifier(formula, index)) {
                return false;
            }

            bool hasStructuredSuffix = match.Alias.AllowStructuredSuffix
                && end < formula.Length
                && formula[end] == '[';
            if (!match.Alias.AllowStructuredSuffix && end < formula.Length && formula[end] == '[') {
                return false;
            }

            if (hasStructuredSuffix) {
                int bracketDepth = 0;
                int cursor = end;
                for (; cursor < formula.Length; cursor++) {
                    if (formula[cursor] == '['
                        && !IsEscapedStructuredReferenceBracket(formula, cursor)) {
                        bracketDepth++;
                    } else if (formula[cursor] == ']'
                        && !IsEscapedStructuredReferenceBracket(formula, cursor)) {
                        bracketDepth--;
                        if (bracketDepth == 0) {
                            end = cursor + 1;
                            break;
                        }
                    }
                }

                if (bracketDepth != 0) {
                    return false;
                }
            }

            if (end < formula.Length && IsFormulaAliasIdentifierCharacter(formula[end])) {
                return false;
            }

            int nextToken = end;
            while (nextToken < formula.Length && char.IsWhiteSpace(formula[nextToken])) {
                nextToken++;
            }

            if (nextToken < formula.Length
                && (formula[nextToken] == '('
                    || formula[nextToken] == '!'
                    || IsStartOfThreeDimensionalReference(formula, nextToken))) {
                return false;
            }

            reference = formula.Substring(index, end - index);
            return true;
        }

        private static bool IsInsideFormulaErrorLiteral(string formula, int index) {
            int start = index;
            while (start > 0 && IsFormulaErrorLiteralCharacter(formula[start - 1])) {
                start--;
            }

            int end = index;
            while (end < formula.Length && IsFormulaErrorLiteralCharacter(formula[end])) {
                end++;
            }

            return start < end
                && formula[start] == '#'
                && TryParseFormulaErrorLiteral(formula.Substring(start, end - start), out _);
        }

        private static bool IsFormulaErrorLiteralCharacter(char character) {
            return char.IsLetterOrDigit(character)
                || character == '#'
                || character == '/'
                || character == '!'
                || character == '?';
        }

        private static bool IsInsideFormulaStructuredReference(string formula, int index) {
            int bracketDepth = 0;
            for (int position = 0; position < index; position++) {
                if (formula[position] == '['
                    && !IsEscapedStructuredReferenceBracket(formula, position)) {
                    bracketDepth++;
                } else if (formula[position] == ']'
                    && !IsEscapedStructuredReferenceBracket(formula, position)
                    && bracketDepth > 0) {
                    bracketDepth--;
                }
            }

            return bracketDepth > 0;
        }

        private static bool IsEscapedStructuredReferenceBracket(string formula, int position) =>
            ExcelFormulaSyntaxTree.IsEscapedStructuredCharacter(formula, position);

        private static bool IsFormulaAliasIdentifierCharacter(char character) {
            return char.IsLetterOrDigit(character) || character == '_' || character == '.' || character == '\\';
        }

        private static bool IsLocalFormulaReferenceMatch(string formula, ExcelFormulaReferenceCandidate match) {
            if (match.Index < 0 || match.Index + match.Length > formula.Length) {
                return false;
            }

            string originalToken = formula.Substring(match.Index, match.Length);
            if (originalToken.IndexOf('[') >= 0 || originalToken.IndexOf(']') >= 0) {
                return false;
            }

            if (match.Index > 0 && formula[match.Index - 1] == ']') {
                return false;
            }

            if (match.Reference.Qualifier is string qualifier) {
                if (qualifier.IndexOf('[') >= 0 || qualifier.IndexOf(']') >= 0
                    || qualifier.IndexOf(':') >= 0 && (match.HasSpill
                        || !ExcelReference.TryGetThreeDimensionalSheetRange(qualifier, out _, out _))) {
                    return false;
                }
            }

            return true;
        }

        private bool IsFormulaDependencyFunctionToken(string formula, ExcelFormulaReferenceCandidate match) {
            string token = match.Text;
            if (match.Reference.IsQualified
                || match.Reference.Kind != ExcelReferenceKind.Cell
                || match.Reference.Start.ColumnAbsolute
                || match.Reference.Start.RowAbsolute
                || match.HasSpill) {
                return false;
            }

            int cursor = match.Index + match.Length;
            int whitespaceStart = cursor;
            while (cursor < formula.Length && char.IsWhiteSpace(formula[cursor])) {
                cursor++;
            }

            if (cursor >= formula.Length || formula[cursor] != '(') {
                return false;
            }

            return cursor == whitespaceStart
                || ExcelFormulaCapabilities.IsBuiltInFunction(token)
                || _excelDocument.Calculation.TryGetCustomFunction(token, out _);
        }

        private static bool IsStartOfThreeDimensionalReference(string formula, int index) {
            if (index >= formula.Length || formula[index] != ':') {
                return false;
            }

            for (int cursor = index + 1; cursor < formula.Length; cursor++) {
                char character = formula[cursor];
                if (character == '!') {
                    return true;
                }
                if (character == '+'
                    || character == '-'
                    || character == '*'
                    || character == '/'
                    || character == '^'
                    || character == '&'
                    || character == '='
                    || character == '<'
                    || character == '>'
                    || character == ','
                    || character == ';'
                    || character == '('
                    || character == ')') {
                    return false;
                }
            }

            return false;
        }

        private IReadOnlyList<string> GetFormulaDependencyIssues(
            string? sourceCellReference,
            IReadOnlyList<string> dependencies,
            FormulaDependencyInspectionContext inspectionContext) {
            if (dependencies.Count == 0) {
                return Array.Empty<string>();
            }

            var issues = new List<string>();
            string? sourceReference = NormalizeFormulaCellReference(sourceCellReference);
            foreach (string dependency in dependencies) {
                if (!TryResolveFormulaDependencyReference(
                    dependency,
                    out ExcelSheet dependencySheet,
                    out int r1,
                    out int c1,
                    out int r2,
                    out int c2,
                    out _)) {
                    issues.Add($"Cannot resolve dependency '{dependency}'.");
                    continue;
                }

                if (sourceReference != null
                    && string.Equals(dependencySheet.Name, Name, StringComparison.OrdinalIgnoreCase)
                    && TryParseCellReference(sourceReference, out int sourceRow, out int sourceColumn)
                    && sourceRow >= r1 && sourceRow <= r2 && sourceColumn >= c1 && sourceColumn <= c2) {
                    issues.Add($"Dependency '{dependency}' references its own formula cell.");
                }

                bool sameSheet = string.Equals(dependencySheet.Name, Name, StringComparison.OrdinalIgnoreCase);
                foreach ((int row, int column, FormulaDependencyProblem problem) in inspectionContext.FindProblems(
                    dependencySheet, r1, c1, r2, c2, sameSheet ? sourceReference : null)) {
                    string formattedDependencyCell = $"{dependencySheet.Name}!{ExcelA1.CellReference(row, column)}";
                    if ((problem & FormulaDependencyProblem.MissingValue) != 0) {
                        issues.Add($"Dependency '{formattedDependencyCell}' is a formula without a cached result.");
                    }
                    if ((problem & FormulaDependencyProblem.Unsupported) != 0) {
                        issues.Add($"Dependency '{formattedDependencyCell}' contains a formula outside the lightweight evaluator support.");
                    }
                }
            }

            return issues
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(issue => issue, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private string NormalizeFormulaDependencyReference(string reference, int? sourceRow) {
            string normalized = reference.Trim().Replace("$", string.Empty);
            if (normalized.EndsWith("#", StringComparison.Ordinal)) {
                normalized = normalized.Substring(0, normalized.Length - 1);
            }
            if (TryResolveFormulaDependencyReference(
                normalized,
                sourceRow,
                out ExcelSheet sheet,
                out _,
                out _,
                out _,
                out _,
                out string address)) {
                return $"{sheet.Name}!{address}";
            }

            return normalized;
        }

        private bool TryResolveFormulaDependencyReference(
            string token,
            out ExcelSheet sheet,
            out int r1,
            out int c1,
            out int r2,
            out int c2,
            out string address) {
            return TryResolveFormulaDependencyReference(token, null, out sheet, out r1, out c1, out r2, out c2, out address);
        }

        private bool TryResolveFormulaDependencyReference(
            string token,
            int? sourceRow,
            out ExcelSheet sheet,
            out int r1,
            out int c1,
            out int r2,
            out int c2,
            out string address) {
            // Dependencies keep whole columns and rows as written.
            if (TryResolveFormulaRangeReference(token, sourceRow, out sheet, out r1, out c1, out r2, out c2, allowWholeRange: false)) {
                string start = ExcelA1.CellReference(r1, c1);
                string end = ExcelA1.CellReference(r2, c2);
                address = r1 == r2 && c1 == c2 ? start : start + ":" + end;
                return true;
            }

            sheet = this;
            r1 = c1 = r2 = c2 = 0;
            address = string.Empty;
            return TryParseQualifiedFormulaWholeRange(
                token,
                null,
                out sheet,
                out r1,
                out c1,
                out r2,
                out c2,
                out address);
        }

        private static string MaskFormulaStringLiterals(string formula) {
            var builder = new StringBuilder(formula.Length);
            bool inString = false;
            for (int i = 0; i < formula.Length; i++) {
                char character = formula[i];
                if (character == '"') {
                    builder.Append(' ');
                    if (inString && i + 1 < formula.Length && formula[i + 1] == '"') {
                        i++;
                        builder.Append(' ');
                        continue;
                    }

                    inString = !inString;
                    continue;
                }

                builder.Append(inString ? ' ' : character);
            }

            return builder.ToString();
        }

        private static bool IsInsideQuotedFormulaSheetQualifier(string formula, int index) {
            for (int start = 0; start < formula.Length; start++) {
                if (formula[start] != '\'') {
                    continue;
                }

                int cursor = start + 1;
                while (cursor < formula.Length) {
                    if (formula[cursor] != '\'') {
                        cursor++;
                        continue;
                    }
                    if (cursor + 1 < formula.Length && formula[cursor + 1] == '\'') {
                        cursor += 2;
                        continue;
                    }

                    break;
                }

                if (cursor >= formula.Length) {
                    return false;
                }
                if (cursor + 1 >= formula.Length || formula[cursor + 1] != '!') {
                    continue;
                }

                if (index > start && index <= cursor) {
                    return true;
                }
                start = cursor;
            }

            return false;
        }

        private static string MaskFormulaStructuredReferenceSegments(string formula) {
            var builder = new StringBuilder(formula.Length);
            int bracketDepth = 0;
            for (int index = 0; index < formula.Length; index++) {
                char character = formula[index];
                if (character == '['
                    && !IsEscapedStructuredReferenceBracket(formula, index)) {
                    bracketDepth++;
                    builder.Append(' ');
                } else if (character == ']'
                    && !IsEscapedStructuredReferenceBracket(formula, index)
                    && bracketDepth > 0) {
                    bracketDepth--;
                    builder.Append(' ');
                } else {
                    builder.Append(bracketDepth > 0 ? ' ' : character);
                }
            }

            return builder.ToString();
        }
    }
}
