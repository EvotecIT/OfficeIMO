using System.Globalization;
using OfficeIMO.Reporting.Model;
using Expr = OfficeIMO.Reporting.Model.ReportExpressionDefinition;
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

    // The direction record permits one field dependency. Prove the same ascending
    // direction for both null states from the parsed expression. No row is read.
    private static bool IsAscendingNullGuard(string source, string operand) {
        var order = CrystalDeclarativeFormula.Compile("Group order", source, CrystalSavedFieldType.Number,
            (name, kind) => {
                Require(kind == CrystalDeclarativeFormula.ReferenceKind.Field
                    && string.Equals(name, operand, StringComparison.OrdinalIgnoreCase), "Group direction operand");
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, true,
                    (_, _) => throw Unsupported("Dynamic group direction"), IsDatabaseField: true,
                    Definition: new Expr.Field(operand));
            });
        return order.Definition is Expr.ConditionalNumber(
            Expr.Comparison(Expr.IsNull(Expr.Field), Expr.BooleanLiteral(true), ReportComparisonOperator.Equal, ReportComparisonKind.Boolean),
            Expr.IntegerLiteral(2), Expr.IntegerLiteral(2), false);
    }

    private void ReadFieldSelection(string source, IReadOnlyList<(string Name, int Pool, int Index)> references,
        bool modern, bool integerSelection, bool requiresDateGuard) {
        Require(_include is null && references.Count > 0, "Record selection dependencies");
        if (!modern && references.Count >= 2) {
            Require(references.Count == 2 && references.Count(item => item.Pool == 5) == 1, "Unresolved selection parameter");
        }
        var inputs = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
        int first = -1;
        bool parameterized = false;
        foreach (var reference in references) {
            if (reference.Pool == 5) {
                Require((uint)reference.Index < (uint)_parameters.Count, "Unresolved selection parameter");
                var parameter = _parameters[reference.Index];
                Require(reference.Name == "?" + parameter.Name && !parameter.AllowsNull
                    && !parameter.AllowsRange && !parameter.AllowsMultipleValues
                    && (parameter.ValueType == typeof(double) || parameter.ValueType == typeof(string)
                        || parameter.ValueType == typeof(DateTime)), "Conflicting selection parameter");
                parameterized = true;
            } else {
                var field = Resolve(reference);
                Require(field.Type is CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32 or CrystalSavedFieldType.String
                    or CrystalSavedFieldType.Number || modern && field.Type is CrystalSavedFieldType.Currency
                        or CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime, "Record selection field type");
                if (first < 0) first = reference.Index;
            }
            Require(!inputs.ContainsKey(reference.Name), "Duplicate record selection field");
            var operand = DeclarativeOperand(reference, _ => throw Unsupported("Record selection calculated field"));
            inputs.Add(reference.Name, reference.Pool == 0 && operand.Type == CrystalSavedFieldType.Number && !operand.IsInteger
                ? operand with { Value = (scope, token) => operand.Value(scope, token) is double value
                    ? CrystalDeclarativeFormula.Finite(value, reference.Name) : null }
                : operand);
        }
        Require(first >= 0, "Record selection without a field");
        var used = new HashSet<string>(inputs.Comparer);
        var predicate = CrystalDeclarativeFormula.Compile("Record Selection", source, CrystalSavedFieldType.Boolean, (name, kind) => {
            if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !inputs.TryGetValue(name, out var input))
                throw Unsupported("Unlisted record selection field");
            used.Add(name);
            return input;
        }, allowVersionFourteenFunctions: modern);
        Require(used.Count == inputs.Count, "Unused record selection field");
        Require(!predicate.RequiresPrintPass && predicate.RequiresDetailRows, "Record selection evaluation scope");
        var projection = ProjectSelection(first, predicate.Definition);
        Require(!requiresDateGuard || projection is ReportRecordSelection.NotNull, "Date selection attributes");
        Require(modern || integerSelection || projection is ReportRecordSelection.TextEquals or ReportRecordSelection.TextEqualsParameter
            or ReportRecordSelection.NumberAtLeastParameter or ReportRecordSelection.TextContainsPatternParameter
            or ReportRecordSelection.LinkedIntegerEquals, "Record selection producer");
        _include = (row, scope, token) => predicate.Evaluate(scope.WithRecord(row), token) is true;
        _selection = projection;
        _recordSelectionUsesParameters = parameterized;
    }

    // Keep the compact operations consumed by the saved-data, link and RDL writers.
    // Every selected row is evaluated by the same typed formula, including these cases.
    private ReportRecordSelection ProjectSelection(int fieldIndex, Expr? expression) {
        var field = _fields[fieldIndex];
        switch (expression) {
            case Expr.Comparison(Expr.Field(var linked), Expr.NumberParameter(var key),
                ReportComparisonOperator.Equal, ReportComparisonKind.Number)
                when _sharedProgram is { Role: SharedNumberRole.Update } && _parameterLinks is { Count: 1 }
                    && _parameterLinks.Values.Single().SelectionField == fieldIndex
                    && linked == field.Name && field.Type == CrystalSavedFieldType.Int32:
                return new ReportRecordSelection.LinkedIntegerEquals(linked, key);
            case Expr.Comparison(Expr.FormulaNumberField(var number), Expr.NumberParameter(var minimum),
                ReportComparisonOperator.GreaterThanOrEqual, ReportComparisonKind.Number):
                return new ReportRecordSelection.NumberAtLeastParameter(number, minimum);
            case Expr.Comparison(Expr.FormulaField(var name, false), Expr.TextParameter(var parameter),
                ReportComparisonOperator.Equal, ReportComparisonKind.OrdinalText):
                return new ReportRecordSelection.TextEqualsParameter(name, parameter);
            case Expr.Comparison(Expr.FormulaField(var name, false), Expr.Literal(var text),
                ReportComparisonOperator.Equal, ReportComparisonKind.OrdinalText):
                return new ReportRecordSelection.TextEquals(name, text);
            case Expr.LogicalNegation(Expr.Comparison(Expr.IsNull(Expr.FormulaField(var date, true)), Expr.BooleanLiteral(true),
                ReportComparisonOperator.Equal, ReportComparisonKind.Boolean)):
                return new ReportRecordSelection.NotNull(date);
            case Expr.Comparison(Expr.ConditionalBoolean(
                Expr.Comparison(Expr.TextParameter(var filter), Expr.Literal(""), ReportComparisonOperator.Equal, ReportComparisonKind.OrdinalText),
                Expr.BooleanLiteral(true), Expr.TextPattern(Expr.FormulaField(var column, false),
                    Expr.TextConcatenation([Expr.Literal("*"), Expr.TextParameter(var match), Expr.Literal("*")])), false),
                Expr.BooleanLiteral(true), ReportComparisonOperator.Equal, ReportComparisonKind.Boolean) when filter == match:
                return new ReportRecordSelection.TextContainsPatternParameter(column, filter);
            case null:
                return new ReportRecordSelection.RuntimePredicate(field.Name);
            default:
                return new ReportRecordSelection.RowPredicate(field.Name, expression);
        }
    }
}
