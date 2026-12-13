using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Dictionary<string, int>? _numberLocals;

        // A straight-line sequence of single assignments. Bind each slot only after parsing
        // its initializer so neither a forward reference nor a self-reference can read a default.
        private Operand ReadLocalNumbers() {
            var slots = _numberLocals = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var assignments = new List<Operand>();
            do {
                Expect(TokenKind.Word, "NumberVar");
                string variable = ReadLocalName();
                Require(slots.Count < 16 && !slots.ContainsKey(variable), "Expected distinct local numeric variables.");
                Operand value;
                if (Take(TokenKind.Symbol, ":=")) {
                    value = ReadValue(0);
                } else {
                    Expect(TokenKind.Symbol, ";");
                    Expect(TokenKind.Word, "If");
                    var test = ReadCondition(0);
                    Expect(TokenKind.Word, "Then");
                    Expect(TokenKind.Word, variable);
                    Expect(TokenKind.Symbol, ":=");
                    var positive = ReadValue(0);
                    Expect(TokenKind.Word, "Else");
                    Expect(TokenKind.Word, variable);
                    Expect(TokenKind.Symbol, ":=");
                    value = Conditional(test, positive, ReadValue(0));
                }
                Require(value.Type == CrystalSavedFieldType.Number && value.PrintUsage == PrintFields.None,
                    "Local number assignments require numeric values outside the print pass.");
                Expect(TokenKind.Symbol, ";");
                slots.Add(variable, assignments.Count);
                assignments.Add(value);
            } while (Take(TokenKind.Word, "Local"));

            var result = ReadValue(0);
            Require(result.Type == CrystalSavedFieldType.Number && result.PrintUsage == PrintFields.None,
                "The numeric formula must return a number outside the print pass.");
            string name = _name;
            return new Operand(CrystalSavedFieldType.Number, result.RequiresDetailRows || assignments.Any(item => item.RequiresDetailRows),
                (scope, token) => {
                    token.ThrowIfCancellationRequested();
                    scope.SpendWork(assignments.Count + 1);
                    var values = new double[assignments.Count];
                    var local = scope.WithFormulaNumbers(values);
                    for (int i = 0; i < assignments.Count; i++) {
                        token.ThrowIfCancellationRequested();
                        if (assignments[i].Value(local, token) is not double number) return null;
                        values[i] = Finite(number, name);
                    }
                    return result.Value(local, token);
                }, 1 + Math.Max(result.Depth, assignments.Max(item => item.Depth)), IsInteger: result.IsInteger);
        }
    }
}
