using System.Globalization;
using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private bool _compactSelectionGroup;
    private (string Source, string Name, int Index)? _groupSelection;

    private void BindDistinctSelection((string Source, string Name, int Index) selection) {
        var summary = _sums.SingleOrDefault(item => item.Index == selection.Index);
        Require(_group is { Child: not null, TopGroups: null, NumericKey: null }
            && !_compactSelectionGroup && _mapAxes.Count == 0 && _parameters.Count == 0
            && _calculatedSummaries.Count == 0 && _readPassNumbers.Count == 0 && _runningSumSources.Count == 0
            && _nestedGroups.All(item => !item.Group.IsCalendarWeek)
            && (_selection is null or ReportRecordSelection.RowPredicate)
            && summary is { Operation: ReportSummaryOperation.DistinctCount, GroupLevel: >= 2, Calculation: null }
            && summary.GroupLevel <= _nestedGroups.Count + 1 && selection.Name == "DistinctCount of " + summary.Field
            && _fields.Any(field => field.Name == summary.Field && field.Type == CrystalSavedFieldType.Int32),
            "Nested distinct count selection");
        string groupKey = _nestedGroups[summary!.GroupLevel - 2].Group.Field;
        var tokens = new CrystalFormulaTokens(selection.Source, "Group Selection");
        Require(tokens.Read() is { Kind: TokenKind.Word } word && word.Text.Equals("DistinctCount", StringComparison.OrdinalIgnoreCase)
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: "(" }
            && tokens.Read() is { Kind: TokenKind.Field } field && field.Text == summary.Field
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: "," }
            && tokens.Read() is { Kind: TokenKind.Field } key && key.Text == groupKey
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: ")" }
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: ">" }, "Group selection distinct count or key");
        var literal = tokens.Read();
        int threshold = 0;
        Require(literal.Kind == TokenKind.Integer && int.TryParse(literal.Text, NumberStyles.None, CultureInfo.InvariantCulture, out threshold)
            && tokens.Read().Kind == TokenKind.End, "Distinct count threshold");
        _group = _group! with { DistinctSelection = new ReportDistinctGroupSelection(summary.GroupLevel, summary.Index, threshold) };
    }

    private void BindCurrencySelection(bool xiSelectionOptions) {
        if (!_compactSelectionGroup && _groupSelection is null) return;
        Require(xiSelectionOptions && _compactSelectionGroup && _group is { Child: null, TopGroups: null }
            && _mapAxes.Count == 0 && _parameters.Count == 0 && _calculatedSummaries.Count == 0 && _runningSumSources.Count == 0
            && _sums.All(item => item.Operation == ReportSummaryOperation.Sum && !item.SumIntegerAsNumber)
            && (_groupSelection is null ? _selection is ReportRecordSelection.TextSet : _selection is null),
            "XI compact group selection");
        if (_groupSelection is not { } selection) return;
        var summary = _sums.SingleOrDefault(item => item.Index == selection.Index);
        Require(summary is { InGroup: true, AsPercentageOfReport: false, Calculation: null }
            && selection.Name == "Sum of " + summary.Field
            && _fields.Any(field => field.Name == summary.Field && field.Type == CrystalSavedFieldType.Currency),
            "Group selection Currency summary");

        var tokens = new CrystalFormulaTokens(selection.Source, "Group Selection");
        Require(tokens.Read() is { Kind: TokenKind.Word } word && word.Text.Equals("Sum", StringComparison.OrdinalIgnoreCase)
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: "(" }
            && tokens.Read() is { Kind: TokenKind.Field } field && field.Text == summary!.Field
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: "," }
            && tokens.Read() is { Kind: TokenKind.Field } key && key.Text == _group!.Field
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: ")" }
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: ">=" }
            && tokens.Read() is { Kind: TokenKind.Symbol, Text: "$" }, "Group selection sum or key");
        decimal minimum = ReadSelectionAmount(tokens);
        Require(tokens.Read().Kind == TokenKind.End, "Additional group selection terms");
        _group = _group! with { Minimum = new ReportGroupMinimum(summary!.Field, minimum) };
    }

    private static decimal ReadSelectionAmount(CrystalFormulaTokens tokens) {
        var literal = tokens.Read();
        decimal amount = 0;
        Require(literal.Kind is TokenKind.Integer or TokenKind.Decimal && literal.Text.Length <= 20
            && decimal.TryParse(literal.Text, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out amount),
            "Selection amount literal");
        return CrystalDeclarativeFormula.RequireCurrency(amount, "Selection");
    }

    private bool TryReadTextSet(string source, IReadOnlyList<(string Name, int Pool, int Index)> references) {
        var tokens = new CrystalFormulaTokens(source, "Record Selection");
        var first = tokens.Read();
        if (first.Kind != TokenKind.Field || tokens.Read() is not { Kind: TokenKind.Word } word
            || !word.Text.Equals("in", StringComparison.OrdinalIgnoreCase)) return false;
        string field = references[0].Name;
        Require(_include is null && first.Text == field, "Record selection membership field");
        Expect(TokenKind.Symbol, "[");
        var choices = new List<string>();
        while (true) {
            var choice = tokens.Read();
            Require(choice.Kind == TokenKind.String, "Record selection text list");
            choices.Add(choice.Text);
            var delimiter = tokens.Read();
            if (delimiter is { Kind: TokenKind.Symbol, Text: "]" }) break;
            Require(delimiter is { Kind: TokenKind.Symbol, Text: "," }, "Record selection list delimiter");
        }

        string? amount = null;
        decimal minimum = 0;
        if (references.Count == 2) {
            var value = Resolve(references[1]);
            Require(value.Type == CrystalSavedFieldType.Currency, "Record selection amount field");
            amount = value.Name;
            Expect(TokenKind.Word, "and");
            Expect(TokenKind.Field, amount);
            Expect(TokenKind.Symbol, ">=");
            Expect(TokenKind.Symbol, "$");
            minimum = ReadSelectionAmount(tokens);
        }
        Require(tokens.Read().Kind == TokenKind.End, "Additional record selection terms");
        _selection = new ReportRecordSelection.TextSet(field, choices, amount, minimum);
        var allowed = new HashSet<string>(choices, StringComparer.Ordinal);
        _include = (row, scope, _) => {
            if (row[field] is not string text) return false;
            scope.SpendWork(text.Length);
            return allowed.Contains(text) && (amount is null || (row[amount] is decimal money
                && CrystalDeclarativeFormula.RequireCurrency(money, amount) >= minimum));
        };
        return true;

        void Expect(TokenKind kind, string text) {
            var token = tokens.Read();
            Require(token.Kind == kind && string.Equals(token.Text, text, kind == TokenKind.Word
                ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal), "Record selection membership syntax");
        }
    }

    private void ReadFieldSelection(string source, IReadOnlyList<(string Name, int Pool, int Index)> references, bool isVersionFourteen) {
        Require(_include is null, "Duplicate record selection");
        var fields = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
        foreach (var reference in references) {
            var field = Resolve(reference);
            Require(field.Type is CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32 or CrystalSavedFieldType.String
                || (isVersionFourteen && field.Type == CrystalSavedFieldType.Date), "Record selection field type");
            Require(!fields.ContainsKey(field.Name), "Duplicate record selection field");
            fields.Add(field.Name, DeclarativeOperand(reference, _ => throw Unsupported("Record selection calculated field")));
        }

        var used = new HashSet<string>(fields.Comparer);
        var predicate = CrystalDeclarativeFormula.Compile("Record Selection", source, CrystalSavedFieldType.Boolean, (name, kind) => {
            if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !fields.TryGetValue(name, out var field)) {
                throw Unsupported("Unlisted record selection field");
            }
            used.Add(name);
            return field;
        });
        Require(used.Count == fields.Count, "Unused record selection field");
        if (predicate.RequiresPrintPass || predicate.Definition is not { } expression) {
            throw Unsupported("Record selection evaluation scope");
        }

        _include = (row, scope, token) => predicate.Evaluate(scope.WithRecord(row), token) is true;
        _selection = new ReportRecordSelection.RowPredicate(references[0].Name, expression);
    }
}
