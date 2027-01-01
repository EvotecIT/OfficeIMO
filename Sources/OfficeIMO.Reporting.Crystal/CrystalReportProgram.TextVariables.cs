namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private readonly HashSet<string> _textTemporaries = new(StringComparer.OrdinalIgnoreCase);

    // A report-scope StringVar can be local to this invocation only when the
    // declaration initializes it and no use can escape the declaring block.
    private void ReadInitializedText(int ordinal, string name, string source,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata, CrystalRecordReader formula) {
        const string feature = "Initialized report text variable";
        var capacity = metadata.Fork();
        Require(_declaredVariables is null && references.Length != 0 && ReadDeclarativeType(metadata) == CrystalSavedFieldType.String
            && formula.Matches([0, 0, 1, .. new byte[7], references.Length == 1 ? (byte)0 : (byte)1, 0, 1, .. new byte[6]]), feature);
        capacity.Skip(8);
        int maximum = capacity.ReadInt32() / 2 - 1;
        var inputs = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
        foreach (var reference in references) {
            Require(reference.Pool == 0 && !inputs.ContainsKey(reference.Name), feature);
            inputs.Add(reference.Name, DeclarativeOperand(reference, _ => throw Unsupported(feature)));
        }
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var symbols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var program = CrystalDeclarativeFormula.CompileTextVariables(name, source, maximum, symbols, (field, kind) => {
            if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !inputs.TryGetValue(field, out var input))
                throw Unsupported(feature);
            used.Add(field);
            return input;
        });
        Require(used.Count == inputs.Count && symbols.Count > 0 && !program.RequiresPrintPass, feature);
        _textTemporaries.UnionWith(symbols);
        _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.String, program));
    }
}
