namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    // All row expressions must resolve exactly the columns and scalar parameters
    // listed by the producer. Keep references local to this one compilation.
    private sealed class RowInputs(string description, StringComparer comparer) {
        private readonly Dictionary<string, CrystalDeclarativeFormula.Operand> _inputs = new(comparer);
        private readonly HashSet<string> _used = new(comparer);

        internal void Add(string name, CrystalDeclarativeFormula.Operand operand) {
            Require(!_inputs.ContainsKey(name), "Duplicate " + description);
            _inputs.Add(name, operand);
        }

        internal CrystalDeclarativeFormula.Operand Read(string symbol, CrystalDeclarativeFormula.ReferenceKind kind) {
            if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !_inputs.TryGetValue(symbol, out var input))
                throw Unsupported("Unlisted " + description);
            _used.Add(symbol);
            return input;
        }

        internal void CheckUsage() => Require(_used.Count == _inputs.Count, "Unused " + description);
    }

    private RowInputs BindRowInputs(IReadOnlyList<(string Name, int Pool, int Index)> references,
        string description, bool allowParameters = false, bool caseSensitive = false, bool checkNumbers = false) {
        var inputs = new RowInputs(description, caseSensitive ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);
        foreach (var reference in references) {
            if (allowParameters && reference.Pool == 5) {
                Require((uint)reference.Index < (uint)_parameters.Count, "Unresolved selection parameter");
                var parameter = _parameters[reference.Index];
                Require(reference.Name == "?" + parameter.Name && !parameter.AllowsNull
                    && !parameter.AllowsRange && !parameter.AllowsMultipleValues
                    && (parameter.ValueType == typeof(double) || parameter.ValueType == typeof(string)
                        || parameter.ValueType == typeof(DateTime)), "Conflicting scalar parameter");
            } else {
                Require(reference.Pool == 0, description);
            }
            var operand = DeclarativeOperand(reference, _ => throw Unsupported(description));
            if (checkNumbers && reference.Pool == 0 && operand.Type == CrystalSavedFieldType.Number && !operand.IsInteger) {
                inputs.Add(reference.Name, operand with { Value = (scope, token) =>
                    operand.Value(scope, token) is double value ? CrystalDeclarativeFormula.Finite(value, reference.Name) : null });
            } else inputs.Add(reference.Name, operand);
        }
        return inputs;
    }
}
