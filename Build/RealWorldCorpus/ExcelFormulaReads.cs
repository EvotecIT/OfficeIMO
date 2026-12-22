using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Excel;

namespace OfficeIMO.RealWorldCorpus;

/// <summary>What a formula says and reads through its defined names, INDIRECT and OFFSET, besides its direct references.</summary>
internal sealed class ExcelFormulaReads {
    /// <summary>Any sheet, for a reference that is only known once the formula is calculated.</summary>
    internal const string AnySheet = "";

    internal string? Reason { get; set; }
    internal HashSet<(string Sheet, ExcelCellArea Area)> Areas { get; } = new();
    /// <summary>References the formula writes down without reading them, unless a name it uses does.</summary>
    internal HashSet<(string Sheet, ExcelCellArea Area)> NotRead { get; } = new();
    /// <summary>Sheets on which the formula reads cells that could not be told from the file.</summary>
    internal HashSet<string> Unresolved { get; } = new(StringComparer.Ordinal);

    internal void Add(ExcelFormulaReads other) {
        Reason ??= other.Reason;
        Areas.UnionWith(other.Areas);
        Unresolved.UnionWith(other.Unresolved);
    }
}

/// <summary>
/// Follows defined names as the formula's sheet sees them, and finds the cells INDIRECT and OFFSET point at. Their arguments
/// are read from the values saved in the file: literals, single cells, joined text and sums. Anything else stays unresolved.
/// </summary>
internal sealed partial class ExcelFormulaReader {
    // The value of an empty cell: no text, or zero.
    private static readonly object Blank = new();

    // Table names belong to the workbook, so any of its sheets finds them.
    private readonly ExcelSheet? _anySheet;
    private readonly Dictionary<string, ExcelSheet> _sheets = new(StringComparer.Ordinal);
    private readonly Dictionary<(string? Sheet, string Name), ExcelNamedRangeInfo> _names = new();
    private readonly Dictionary<ExcelNamedRangeInfo, Inspection> _definitions = new();
    private readonly Dictionary<ExcelNamedRangeInfo, ExcelFormulaReads> _followed = new();

    internal ExcelFormulaReader(ExcelDocument document) {
        _anySheet = document.Sheets.FirstOrDefault();
        foreach (ExcelSheet sheet in document.Sheets) _sheets.TryAdd(ExcelFormulaAnalysis.SheetKey(sheet.Name), sheet);
        foreach (ExcelNamedRangeInfo name in document.GetNamedRanges()) _names.TryAdd((Scope(name), name.Name.ToUpperInvariant()), name);
    }

    /// <summary>One formula or definition by itself: the names it uses are listed, not followed.</summary>
    private sealed class Inspection {
        internal ExcelFormulaReads Reads { get; } = new();
        internal List<ExcelNamedRangeInfo> Names { get; } = new();
    }

    /// <summary>What a reference points at. Known without an area is #REF!; when it is not known, the sheet may still be.</summary>
    private readonly record struct Target(string Sheet, ExcelCellArea? Area, bool Known) {
        internal static readonly Target Unknown = new(ExcelFormulaReads.AnySheet, null, false);
    }

    /// <summary>Where a text is read from. A definition has no cell, and a workbook name's definition has no sheet either.</summary>
    private readonly record struct Place(string? Sheet, int Row, int Column) {
        internal bool IsCell => Row > 0;
    }

    internal ExcelFormulaReads Read(string formula, string sheet, int row, int column) {
        Inspection own = Inspect(formula, new Place(ExcelFormulaAnalysis.SheetKey(sheet), row, column));
        foreach (ExcelNamedRangeInfo name in own.Names) own.Reads.Add(Follow(name));
        return own.Reads;
    }

    // Names can form long chains and even cycles, so they are walked with a list instead of recursion.
    private ExcelFormulaReads Follow(ExcelNamedRangeInfo start) {
        if (_followed.TryGetValue(start, out ExcelFormulaReads? reads)) return reads;
        reads = new ExcelFormulaReads();
        var pending = new Stack<ExcelNamedRangeInfo>();
        var seen = new HashSet<ExcelNamedRangeInfo> { start };
        pending.Push(start);
        while (pending.TryPop(out ExcelNamedRangeInfo? name)) {
            if (!_definitions.TryGetValue(name, out Inspection? definition)) _definitions.Add(name, definition = Inspect(name.Reference, new Place(Scope(name), 0, 0)));
            reads.Add(definition.Reads);
            foreach (ExcelNamedRangeInfo next in definition.Names) if (seen.Add(next)) pending.Push(next);
        }
        _followed.Add(start, reads);
        return reads;
    }

    private static string? Scope(ExcelNamedRangeInfo name) => name.SheetName == null ? null : ExcelFormulaAnalysis.SheetKey(name.SheetName);

    // A name of the sheet itself hides the workbook's name of the same spelling. Sheet1!Rate is the name as Sheet1 sees it.
    private ExcelNamedRangeInfo? Find(string name, string? sheet) {
        int separator = name.LastIndexOf('!');
        if (separator >= 0) sheet = SheetKeyOf(name[..separator]);
        name = name[(separator + 1)..].ToUpperInvariant();
        return sheet != null && _names.TryGetValue((sheet, name), out ExcelNamedRangeInfo? local) ? local : _names.GetValueOrDefault((null, name));
    }

    private static string SheetKeyOf(string qualifier) => ExcelFormulaAnalysis.SheetKey(ExcelReference.NormalizeQualifierForComparison(qualifier));

    private Inspection Inspect(string text, Place place) {
        var found = new Inspection();
        var functions = new HashSet<string>(StringComparer.Ordinal);
        ExcelFormulaSyntaxTree tree = ExcelFormulaSyntaxTree.Parse(text);
        // The variables of LET and the parameters of LAMBDA hide names and functions of the same spelling.
        IReadOnlyList<ExcelSheet.FormulaLexicalBinding> bindings = ExcelSheet.GetFormulaLexicalBindings(StringLiteral().Replace(text, literal => "\"" + new string(' ', literal.Length - 2) + "\""));
        // One rule for every reference, name and dynamic call: it is read unless it is, as a whole, the starting point of an
        // OFFSET with a known result, or the argument of a function that only looks at its position, size or formula.
        var positions = new HashSet<(int Start, int End)>();
        var direct = new HashSet<(string, ExcelCellArea)>();
        int position = 0;
        foreach (ExcelFormulaSyntaxNode node in tree.Nodes) {
            int start = position;
            position += node.Text.Length;
            switch (node) {
                case ExcelFormulaNameSyntax name when !IsBound(name.Name) && Find(name.Name, place.Sheet) is { } named:
                    if (positions.Contains((start, position)) && Locate(named) is { Known: true } origin) {
                        found.Reads.NotRead.Add((origin.Sheet, origin.Area!.Value));
                        break;
                    }
                    found.Names.Add(named);
                    if (IsRangeEnd(text, start, position)) found.Reads.Unresolved.Add(ExcelFormulaReads.AnySheet);
                    break;
                // The inspection gives the table columns a cell's formula reads, but not those inside a definition.
                case ExcelFormulaStructuredReferenceSyntax when !place.IsCell:
                case ExcelFormulaNameSyntax table when !place.IsCell && !IsBound(table.Name):
                    if (_anySheet != null && _anySheet.TryResolveTableReferenceRange(node.Text, null, out ExcelSheet owner, out int top, out int left, out int bottom, out int right)) {
                        found.Reads.Areas.Add((ExcelFormulaAnalysis.SheetKey(owner.Name), new ExcelCellArea(top, left, bottom, right)));
                    } else if (node is ExcelFormulaStructuredReferenceSyntax) {
                        found.Reads.Unresolved.Add(ExcelFormulaReads.AnySheet);
                    }
                    break;
                case ExcelFormulaFunctionSyntax call when !IsBound(call.Name):
                    string function = ExcelFormulaFunctions.Normalize(call.Name);
                    // A name that holds a LAMBDA is called like a function, and its code is in the workbook.
                    if (Find(function, place.Sheet) is { } lambda && lambda.Reference.Contains("LAMBDA(", StringComparison.OrdinalIgnoreCase)) {
                        found.Names.Add(lambda);
                        break;
                    }
                    functions.Add(function);
                    if (function is "INDIRECT" or "OFFSET" or "ROW" or "ROWS" or "COLUMN" or "COLUMNS" or "ISFORMULA" or "FORMULATEXT") ReadCall(function, start, position);
                    break;
                case ExcelFormulaReferenceSyntax reference:
                    bool located = TryLocate(reference.Reference, place, out string sheet, out ExcelCellArea area);
                    // The size of a spill range such as B1# comes from the calculated formula in B1, so that cell is read.
                    if (positions.Contains((start, position)) && !reference.Text.EndsWith('#')) {
                        if (located) found.Reads.NotRead.Add((sheet, area));
                    } else if (place.IsCell) {
                        // The inspection gives a cell's direct references, but not those inside a definition.
                        if (located) direct.Add((sheet, area));
                        // In B1:INDEX(B3:B5,1) the cells in between are only known once the other end is calculated.
                        if (IsRangeEnd(text, start, position)) found.Reads.Unresolved.Add(SheetOf(reference.Reference, place));
                    } else if (located && IsAbsolute(reference.Reference) && !reference.Text.EndsWith('#')) {
                        found.Reads.Areas.Add((sheet, area));
                    } else {
                        found.Reads.Unresolved.Add(SheetOf(reference.Reference, place));
                    }
                    break;
            }

            void ReadCall(string function, int start, int open) {
                while (open < text.Length && text[open] != '(') open++;
                List<string>? arguments = Split(text, open + 1, ',', out int close);
                if (arguments == null || arguments.Count == 0) {
                    found.Reads.Unresolved.Add(ExcelFormulaReads.AnySheet);
                    return;
                }
                (int, int) first = Unwrap(text, open + 1, open + 1 + arguments[0].Length);
                if (function is not ("INDIRECT" or "OFFSET")) {
                    positions.Add(first);
                    // Both ends of a range such as B1:OFFSET(B1,1,0) are only positions here.
                    int end = open + 1;
                    foreach (string part in Split(arguments[0] + ")", 0, ':', out _) ?? new List<string>()) {
                        positions.Add(Unwrap(text, end, end + part.Length));
                        end += part.Length + 1;
                    }
                    return;
                }
                Target target = Locate(function, arguments, open + 1, place, bindings, out ExcelNamedRangeInfo? named, out bool external);
                if (external) {
                    found.Reads.Reason = ExcelFormulaAnalysis.ExternalWorkbook;
                    return;
                }
                if (function == "OFFSET" && target.Known) positions.Add(first);
                if (positions.Contains((start, close + 1)) && (target.Known || named == null)) return;
                // A call at one end of a range, as in A1:OFFSET(A1,3,0), also reads the cells in between.
                if (IsRangeEnd(text, start, close + 1)) found.Reads.Unresolved.Add(ExcelFormulaReads.AnySheet);
                if (named != null) found.Names.Add(named);
                else if (!target.Known) found.Reads.Unresolved.Add(target.Sheet);
                else if (target.Area is { } read) found.Reads.Areas.Add((target.Sheet, read));
            }

            bool IsBound(string name) => bindings.Any(binding => binding.Shadows(name, start, node.Text.Length));
        }
        found.Reads.NotRead.ExceptWith(direct);
        found.Reads.Reason = IsExternal(StringLiteral().Replace(text, "\"\"")) ? ExcelFormulaAnalysis.ExternalWorkbook
            : ExcelFormulaAnalysis.ReasonFor(functions) ?? found.Reads.Reason;
        return found;
    }

    private bool IsExternal(string textWithoutLiterals) {
        foreach (Match match in ExternalReference().Matches(textWithoutLiterals)) {
            if (!match.Groups["sheet"].Success) return true;
            string qualifier = match.Groups["sheet"].Value.Replace("''", "'");
            // A sheet name cannot hold a bracket or a backslash, but it can be called Budget.xls.
            if (qualifier.Contains('[') || qualifier.Contains('\\')) return true;
            if (WorkbookExtension().IsMatch(qualifier) && !_sheets.ContainsKey(ExcelFormulaAnalysis.SheetKey(qualifier))
                && !qualifier.Split(':').All(sheet => _sheets.ContainsKey(ExcelFormulaAnalysis.SheetKey(sheet)))) return true;
        }
        return false;
    }

    private Target Locate(string function, List<string> arguments, int position, Place place, IReadOnlyList<ExcelSheet.FormulaLexicalBinding> bindings, out ExcelNamedRangeInfo? named, out bool external) {
        named = null;
        external = false;
        return function == "OFFSET" ? LocateOffset(arguments, position, place, bindings) : LocateIndirect(arguments, place, out named, out external);
    }

    // The starting point of an OFFSET: a reference, a name for one, or another dynamic call. Its position in the formula
    // tells whether a LET or LAMBDA variable of the same spelling hides the name there.
    private Target LocateOrigin(string text, int position, Place place, IReadOnlyList<ExcelSheet.FormulaLexicalBinding> bindings) {
        (int start, int end) = Unwrap(text, 0, text.Length);
        text = text[start..end];
        position += start;
        IReadOnlyList<ExcelFormulaSyntaxNode> nodes = ExcelFormulaSyntaxTree.Parse(text).Nodes;
        if (nodes.Count == 0 || nodes[0] is ExcelFormulaNameSyntax variable && bindings.Any(binding => binding.Shadows(variable.Name, position, variable.Text.Length))) return Target.Unknown;
        if (nodes is [ExcelFormulaReferenceSyntax reference]) return Locate(reference, place);
        if (nodes is [ExcelFormulaNameSyntax name]) return Find(name.Name, place.Sheet) is { } named ? Locate(named) : Target.Unknown;
        string? function = nodes[0] is ExcelFormulaFunctionSyntax call ? ExcelFormulaFunctions.Normalize(call.Name) : null;
        return function is "INDIRECT" or "OFFSET" && Split(text, text.IndexOf('(') + 1, ',', out int close) is { Count: > 0 } arguments && close == text.Length - 1
            ? Locate(function, arguments, position + text.IndexOf('(') + 1, place, bindings, out _, out _) : Target.Unknown;
    }

    private Target Locate(ExcelNamedRangeInfo name) =>
        ExcelFormulaSyntaxTree.Parse(name.Reference.Trim().TrimStart('=')).Nodes is [ExcelFormulaReferenceSyntax reference] ? Locate(reference, new Place(Scope(name), 0, 0)) : Target.Unknown;

    private Target Locate(ExcelFormulaReferenceSyntax reference, Place place) =>
        TryLocate(reference.Reference, place, out string sheet, out ExcelCellArea area) && _sheets.ContainsKey(sheet) && (place.IsCell || IsAbsolute(reference.Reference)) && !reference.Text.EndsWith('#')
            ? new Target(sheet, area, true) : new Target(sheet, null, false);

    private Target LocateOffset(List<string> arguments, int position, Place place, IReadOnlyList<ExcelSheet.FormulaLexicalBinding> bindings) {
        Target origin = LocateOrigin(arguments[0], position, place, bindings);
        if (origin.Area is not { } area) return origin;
        double? rows = Argument(1, 0), columns = Argument(2, 0), height = Argument(3, area.Bottom - area.Top + 1), width = Argument(4, area.Right - area.Left + 1);
        if (arguments.Count is < 3 or > 5 || rows == null || columns == null || height == null || width == null) return new Target(origin.Sheet, null, false);
        // Excel drops fractions, and a negative size counts up or to the left. Outside the sheet the result is #REF!, which reads nothing.
        double top = area.Top + Math.Truncate(rows.Value), left = area.Left + Math.Truncate(columns.Value), down = Math.Truncate(height.Value), across = Math.Truncate(width.Value);
        double bottom = top + down - Math.Sign(down), right = left + across - Math.Sign(across);
        if (down == 0 || across == 0 || Math.Min(top, bottom) < 1 || Math.Max(top, bottom) > ExcelCellArea.MaxRow || Math.Min(left, right) < 1 || Math.Max(left, right) > ExcelCellArea.MaxColumn) return new Target(origin.Sheet, null, true);
        return new Target(origin.Sheet, new ExcelCellArea((int)Math.Min(top, bottom), (int)Math.Min(left, right), (int)Math.Max(top, bottom), (int)Math.Max(left, right)), true);

        double? Argument(int index, double missing) => index >= arguments.Count || index > 2 && string.IsNullOrWhiteSpace(arguments[index]) ? missing
            : string.IsNullOrWhiteSpace(arguments[index]) ? 0D : Number(Evaluate(arguments[index], place));
    }

    private Target LocateIndirect(List<string> arguments, Place place, out ExcelNamedRangeInfo? named, out bool external) {
        named = null;
        external = false;
        string? target = Text(Evaluate(arguments[0], place))?.Trim();
        double? a1 = arguments.Count < 2 ? 1D : string.IsNullOrWhiteSpace(arguments[1]) ? 0D : Number(Evaluate(arguments[1], place));
        if (target == null || a1 == null || a1 == 0D && !place.IsCell) return Target.Unknown;
        if (external = IsExternal(target)) return Target.Unknown;
        if (ExcelReference.TryParse(target, out ExcelReference? reference, a1 == 0D ? ExcelReferenceStyle.R1C1 : ExcelReferenceStyle.A1, Math.Max(place.Row, 1), Math.Max(place.Column, 1))) {
            return TryLocate(reference!, place, out string sheet, out ExcelCellArea area) ? new Target(sheet, area, true) : new Target(sheet, null, false);
        }
        if (ExcelFormulaSyntaxTree.Parse(target).Nodes is not [ExcelFormulaNameSyntax name] || (named = Find(name.Name, place.Sheet)) == null) return Target.Unknown;
        return Locate(named);
    }

    // A reference in brackets is still that reference.
    private static (int Start, int End) Unwrap(string text, int start, int end) {
        while (true) {
            while (start < end && char.IsWhiteSpace(text[start])) start++;
            while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
            if (end - start < 2 || text[start] != '(' || Split(text, start + 1, '\0', out int close) == null || close != end - 1) return (start, end);
            start++;
            end--;
        }
    }

    private static bool IsRangeEnd(string text, int start, int end) {
        while (true) {
            while (start > 0 && char.IsWhiteSpace(text[start - 1])) start--;
            while (end < text.Length && char.IsWhiteSpace(text[end])) end++;
            if (start > 0 && text[start - 1] == ':' || end < text.Length && text[end] == ':') return true;
            // Go on outside brackets that hold nothing else, but not outside those of a function.
            if (start == 0 || end == text.Length || text[start - 1] != '(' || text[end] != ')' || start > 1 && (char.IsLetterOrDigit(text[start - 2]) || text[start - 2] is '_' or '.')) return false;
            start--;
            end++;
        }
    }

    private static ExcelReference? SingleReference(string text) =>
        ExcelFormulaSyntaxTree.Parse(text.Trim().TrimStart('=')).Nodes is [ExcelFormulaReferenceSyntax reference] && !reference.Text.EndsWith('#') ? reference.Reference : null;

    private static bool IsAbsolute(ExcelReference reference) =>
        (reference.Kind == ExcelReferenceKind.WholeColumn || reference.Start.RowAbsolute && reference.End.RowAbsolute)
        && (reference.Kind == ExcelReferenceKind.WholeRow || reference.Start.ColumnAbsolute && reference.End.ColumnAbsolute);

    private static string SheetOf(ExcelReference reference, Place place) =>
        ExcelReference.TryGetThreeDimensionalSheetRange(reference.Qualifier, out _, out _) ? ExcelFormulaReads.AnySheet
            : reference.IsQualified ? SheetKeyOf(reference.Qualifier!) : place.Sheet ?? ExcelFormulaReads.AnySheet;

    private static bool TryLocate(ExcelReference reference, Place place, out string sheet, out ExcelCellArea area) {
        sheet = SheetOf(reference, place);
        reference.GetBounds(out int top, out int left, out int bottom, out int right);
        area = new ExcelCellArea(top, left, bottom, right);
        return sheet.Length > 0;
    }

    // Literals, single cells, & and + or -. Null when the text needs a calculation this does not do.
    private object? Evaluate(string text, Place place) {
        text = text.Trim();
        while (text.StartsWith('(') && Split(text, 1, '\0', out int close) != null && close == text.Length - 1) text = text[1..^1].Trim();
        if (text.Length == 0) return null;
        int join = LastOperator(text, "&");
        if (join > 0) return Text(Evaluate(text[..join], place)) is { } before && Text(Evaluate(text[(join + 1)..], place)) is { } after ? before + after : null;
        int sum = LastOperator(text, "+-");
        if (sum > 0) return Number(Evaluate(text[..sum], place)) is { } first && Number(Evaluate(text[(sum + 1)..], place)) is { } second ? first + (text[sum] == '-' ? -second : second) : null;
        if (text[0] is '-' or '+') return Number(Evaluate(text[1..], place)) is { } signed ? text[0] == '-' ? -signed : signed : null;
        if (WholeLiteral().IsMatch(text)) return text[1..^1].Replace("\"\"", "\"");
        if (double.TryParse(text, NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out double number)) return number;
        if (text.ToUpperInvariant() is "TRUE" or "TRUE()") return 1D;
        if (text.ToUpperInvariant() is "FALSE" or "FALSE()") return 0D;
        if (SingleReference(text) is not { Kind: ExcelReferenceKind.Cell } reference || !place.IsCell && !IsAbsolute(reference)
            || !TryLocate(reference, place, out string key, out ExcelCellArea area) || !_sheets.TryGetValue(key, out ExcelSheet? sheet)) return null;
        ExcelCellData data = sheet.Cell(area.Top, area.Left).GetValue();
        return data.IsBlank ? Blank : data.HasFormula && data.CachedText == null ? null : data.Value is double or string ? data.Value : null;
    }

    private static string? Text(object? value) => value switch {
        string text => text,
        double number => number.ToString("G15", CultureInfo.InvariantCulture),
        _ => ReferenceEquals(value, Blank) ? string.Empty : null
    };

    private static double? Number(object? value) => value switch {
        double number when double.IsFinite(number) => number,
        string text when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) && double.IsFinite(parsed) => parsed,
        _ => ReferenceEquals(value, Blank) ? 0D : null
    };

    // The last of these operators outside quotes and brackets that has a value on its left.
    private static int LastOperator(string text, string operators) {
        int last = -1;
        Split(text, 0, '\0', out _, index => {
            if (!operators.Contains(text[index])) return;
            string before = text[..index].TrimEnd();
            if (before.Length > 0 && !"+-*/^&=<>,".Contains(before[^1]) && !UnfinishedExponent().IsMatch(before)) last = index;
        });
        return last;
    }

    // Splits at a separator up to the bracket that closes the text before start. Null when a quote or bracket does not close.
    private static List<string>? Split(string text, int start, char separator, out int close, Action<int>? visit = null) {
        var parts = new List<string>();
        int depth = 0, from = start;
        char quote = '\0';
        for (close = start; close < text.Length; close++) {
            char character = text[close];
            if (quote != '\0') {
                if (character == quote) quote = '\0';
            } else if (character is '"' or '\'') {
                quote = character;
            } else if (character is '(' or '{' or '[') {
                depth++;
            } else if (character is ')' or '}' or ']') {
                if (--depth >= 0) continue;
                parts.Add(text[from..close]);
                return parts;
            } else if (depth == 0) {
                visit?.Invoke(close);
                if (character != separator) continue;
                parts.Add(text[from..close]);
                from = close + 1;
            }
        }
        return null;
    }

    [GeneratedRegex("\"(?:[^\"]|\"\")*\"")]
    private static partial Regex StringLiteral();

    [GeneratedRegex("^\"(?:[^\"]|\"\")*\"$")]
    private static partial Regex WholeLiteral();

    [GeneratedRegex(@"(?<![\p{L}\p{N}_$.])[0-9.]+E$", RegexOptions.IgnoreCase)]
    private static partial Regex UnfinishedExponent();

    // [1]Sheet!A1, '[Book.xlsx]Sheet 1'!A1, 'C:\folder\[Book.xls]Sheet'!A1, [1]!Name and 'C:\folder\Book.xls'!Name.
    // A structured reference such as Table1[Amount] has no sheet separator after its bracket.
    [GeneratedRegex(@"'(?<sheet>(?:[^']|'')+)'!|\[[^\[\]]+\][\p{L}\p{N}_. ]*!|(?<sheet>[\p{L}\p{N}_.:]*\.xl\w+)!", RegexOptions.IgnoreCase)]
    private static partial Regex ExternalReference();

    [GeneratedRegex(@"\.xl\w+", RegexOptions.IgnoreCase)]
    private static partial Regex WorkbookExtension();
}
