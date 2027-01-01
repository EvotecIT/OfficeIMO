using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand RandomSample(Operand[] arguments) {
            Require(arguments.Length == 0 || arguments.Length == 1 && arguments[0].Type == FieldType.Number,
                "Rnd requires at most one numeric seed.");
            // The producer's sample sequence cannot be inferred from its selected rows.
            RequiresFreshRows = true;
            return Call(FieldType.Number, arguments, (values, scope, token) =>
                scope.RandomSample(values.Length == 0 ? 1 : (double)values[0], token));
        }

        private Operand ReadParameterFunction(bool array = false) {
            bool presence = Take(TokenKind.Word, "HasValue");
            if (!presence) Expect(TokenKind.Word, "GetValueDescriptions");
            Expect(TokenKind.Symbol, "(");
            string symbol = Read(TokenKind.Field);
            Expect(TokenKind.Symbol, ")");
            Require(symbol.Length > 1 && symbol[0] == '?', "A parameter reference is required.");
            var field = _resolve(symbol, ReferenceKind.Field);
            Require(field.Parameter is not null, "The parameter is not bound to a declaration.");
            var parameter = field.Parameter!;
            if (presence)
                return new Operand(FieldType.Boolean, false, (scope, _) => scope.ParameterValue(parameter.Name) is not null);
            Require(!parameter.AllowsRange && parameter.AllowsMultipleValues == array,
                "Parameter descriptions require a matching discrete value or array.");
            string name = _name;
            return new Operand(FieldType.String, false, (scope, token) => {
                object selected = scope.ParameterValue(parameter.Name) ??
                    throw new ReportException("REPORT_PARAMETER_MISSING", parameter.Name, "The selected parameter has no value.");
                if (!array) return Label(selected);
                object[] values = selected is object[] list ? list : [selected];
                if (values.Length > MaximumArrayLength) throw OutOfRange(name);
                scope.SpendWork(values.Length);
                var result = new object[values.Length];
                for (int i = 0; i < values.Length; i++) result[i] = Label(values[i]);
                return result;

                string Label(object value) {
                    token.ThrowIfCancellationRequested();
                    string? label = null;
                    foreach (var choice in parameter.Choices) {
                        token.ThrowIfCancellationRequested();
                        scope.SpendWork(1L + (choice.Value is string text ? text.Length : 0));
                        if (!Equals(value, choice.Value)) continue;
                        if (label is not null && label != choice.Label)
                            throw new ReportException("CRYSTAL_PARAMETER_DESCRIPTION", parameter.Name, "The value has conflicting descriptions.");
                        label = choice.Label;
                    }
                    if (label is null)
                        throw new ReportException("CRYSTAL_PARAMETER_DESCRIPTION", parameter.Name, "There is no matching parameter description.");
                    if (label.Length > MaxCharacters) throw StringTooLong(name);
                    scope.SpendWork(label.Length);
                    return label;
                }
            });
        }
    }
}
