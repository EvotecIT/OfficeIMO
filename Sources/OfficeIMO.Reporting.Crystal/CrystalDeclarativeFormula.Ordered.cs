using System.Data;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed record OrderedProgram(int Slots, Func<ReportScope, object?[], CancellationToken, object?> Advance);
    private OrderedProgram? _ordered { get; init; }

    internal static CrystalDeclarativeFormula CompileOrderedNumber(string name, string source, bool basicSyntax,
        IDictionary<string, CrystalSavedFieldType> globals,
        Func<string, ReferenceKind, Operand> resolve) {
        var parser = new Parser(name, source, resolve, basicSyntax: basicSyntax) { OrderedGlobals = globals };
        var operand = parser.Compile(CrystalSavedFieldType.Number, declaresCurrentDate: false);
        return new CrystalDeclarativeFormula(source, operand) { _ordered = parser.Ordered };
    }

    internal static ReportReadPassNumber CompileReadNumber(string name, string source, bool basicSyntax,
        IDictionary<string, CrystalSavedFieldType> globals,
        Func<string, ReferenceKind, Operand> resolve) {
        var parser = new Parser(name, source, resolve, basicSyntax: basicSyntax) { OrderedGlobals = globals, IsReadPass = true };
        parser.Compile(CrystalSavedFieldType.Number, declaresCurrentDate: false);
        var program = parser.Ordered!;
        return new ReportReadPassNumber(name, program.Slots, program.Advance);
    }

    internal static CrystalSharedNumberExpression CompileSharedNumber(string name, string source, bool basicSyntax,
        SharedNumberRole role, Func<string, ReferenceKind, Operand> resolve) {
        var symbols = new Dictionary<string, CrystalSavedFieldType>(StringComparer.OrdinalIgnoreCase);
        var parser = new Parser(name, source, resolve, basicSyntax: basicSyntax) { OrderedGlobals = symbols, SharedRole = role };
        var type = role == SharedNumberRole.Reset ? CrystalSavedFieldType.String : CrystalSavedFieldType.Number;
        parser.Compile(type, declaresCurrentDate: false);
        return new CrystalSharedNumberExpression(source, name, symbols.Keys.Single(), role, parser.Ordered!.Advance);
    }

    internal static CrystalDeclarativeFormula CompileTextVariables(string name, string source, int maximum,
        ISet<string> symbols, Func<string, ReferenceKind, Operand> resolve) {
        var parser = new Parser(name, source, resolve) { TextVariables = symbols };
        var body = parser.Compile(CrystalSavedFieldType.String, declaresCurrentDate: false);
        return new CrystalDeclarativeFormula(source, body with {
            Value = (scope, token) => {
                var value = body.Value(scope, token);
                if (value is string text && text.Length > maximum)
                    throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The result exceeds the declared text capacity.");
                return value;
            }
        });
    }

    private sealed partial class Parser {
        internal ISet<string>? TextVariables { get; init; }
        internal SharedNumberRole? SharedRole { get; init; }
        private bool _writesGlobal;
        internal bool IsReadPass { get; init; }
        internal IDictionary<string, CrystalSavedFieldType>? OrderedGlobals { get; init; }
        internal OrderedProgram? Ordered { get; private set; }
    }

    private object? OrderedValue(ReportScope scope, CancellationToken token) {
        // The layout binder requires one visible execution in each unsuppressed detail.
        // Selection and sorting are complete. Reflow and repeated measurement reuse the same results.
        if (scope.Rows.Count == 1 && scope.RunningValues(this, EvaluateRows).TryGetValue(scope.Rows[0], out var value))
            return value;
        throw new ReportException("CRYSTAL_PRINT_COUNTER_SCOPE", "Detail", "The print program requires a selected detail record.");

        IReadOnlyDictionary<DataRow, object?> EvaluateRows() {
            var program = _ordered!;
            var state = new object?[program.Slots];
            var values = new Dictionary<DataRow, object?>();
            foreach (var row in scope.Dataset(CrystalLayoutReader.DatasetName)) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1L + program.Slots);
                values.Add(row, program.Advance(scope.WithRecord(row), state, token));
            }
            return values;
        }
    }
}
