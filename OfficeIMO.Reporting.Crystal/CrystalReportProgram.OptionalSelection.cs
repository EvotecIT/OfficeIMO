using System.Data;
using OfficeIMO.Reporting.Model;
using static OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private void ReadOptionalSelection(string source, (string Name, int Pool, int Index)[] references) {
        Require(_include is null && references.Length % 2 == 0, "Optional selection dependencies");
        var tokens = new CrystalFormulaTokens(source, "Record Selection");
        var clauses = new List<ReportRecordSelection.OptionalMembership>();
        for (int i = 0; i < references.Length; i += 2) {
            var (first, second) = (references[i], references[i + 1]);
            var (parameterReference, fieldReference) = first.Pool == 5 ? (first, second) : (second, first);
            var field = Resolve(fieldReference);
            Require(parameterReference.Pool == 5 && (uint)parameterReference.Index < (uint)_parameters.Count,
                "Unresolved optional selection parameter");
            var parameter = _parameters[parameterReference.Index];
            Require(parameterReference.Name == "?" + parameter.Name && parameter.IsOptional
                && (parameter.AllowsMultipleValues && parameter.ValueType == typeof(string) && field.Type == CrystalSavedFieldType.String
                    || parameter.IsDateOnly && field.Type == CrystalSavedFieldType.Date),
                "Incompatible optional selection field or parameter");
            if (i != 0) Expect(Word, "and");
            Expect(Symbol, "(");
            Expect(Word, "not");
            Expect(Word, "HasValue");
            Expect(Symbol, "(");
            Expect(Field, parameterReference.Name);
            Expect(Symbol, ")");
            Expect(Word, "or");
            Expect(Field, field.Name);
            Expect(Word, "in");
            Expect(Field, parameterReference.Name);
            Expect(Symbol, ")");
            clauses.Add(new ReportRecordSelection.OptionalMembership(field.Name, parameter.Name, parameter.IsDateOnly));
        }
        Expect(End, string.Empty);
        var selection = new ReportRecordSelection.OptionalConjunction(clauses.AsReadOnly());
        _include = (row, scope, token) => MatchesOptionalSelection(selection, row, scope, token);
        _selection = selection;
        _recordSelectionUsesParameters = true;

        void Expect(CrystalFormulaTokens.TokenKind kind, string value) {
            var token = tokens.Read();
            if (token.Kind != kind || !string.Equals(token.Text, value,
                kind == Word ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal)) {
                throw tokens.Unsupported(token.Offset, "The optional parameter selection does not match the declared field and parameter.");
            }
        }
    }

    private static bool MatchesOptionalSelection(ReportRecordSelection.OptionalConjunction selection, DataRow row,
        ReportScope scope, CancellationToken token) {
        foreach (var clause in selection.Clauses) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            object? value = scope.ParameterValue(clause.Parameter);
            if (value is null) continue;
            object field = row[clause.Field];
            bool matches = clause.IsCalendarDate
                ? field is DateTime date && (value is ReportParameterRange range
                    ? range.Contains(date.Date) : Equals(date.Date, value))
                : field is string text && MatchesOptionalText(value, text, scope, token);
            if (!matches) return false;
        }
        return true;
    }

    private static bool MatchesOptionalText(object value, string text, ReportScope scope, CancellationToken token) {
        if (value is string single) return SelectionTextEquals(text, single, scope);
        foreach (object choice in (object[])value) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            if (SelectionTextEquals(text, (string)choice, scope)) return true;
        }
        return false;
    }
}
