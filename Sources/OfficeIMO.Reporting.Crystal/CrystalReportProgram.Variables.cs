namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    // Declarations can precede their parameter bindings. Keep the directory
    // separate until every formula has supplied its names and actual types.
    private void ReadVariableDirectory(CrystalRecordReader opening, CrystalRecordReader records, CancellationToken token) {
        int count = opening.ReadUInt16();
        Require(_declaredVariables is null && count > 0 && count <= _limits.MaxItems && opening.Remaining == 0,
            "Report variable directory");
        var declared = new Dictionary<string, CrystalSavedFieldType>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            var variable = records.ReadRecord(0x0118, Schema);
            string name = ReadString(variable);
            Require(!declared.ContainsKey(name) && variable.Remaining == 2, VariableBindingDiagnostic);
            var type = variable.ReadNarrow() switch {
                1 => CrystalSavedFieldType.Number,
                7 when SharedNumberName is null => CrystalSavedFieldType.String,
                _ => throw Unsupported(VariableBindingDiagnostic)
            };
            Require(variable.ReadNarrow() == (SharedNumberName is null ? 1 : 0), VariableBindingDiagnostic);
            declared.Add(name, type);
        }
        Require(records.ReadRecord(0x0117, Schema).Remaining == 0, VariableBindingDiagnostic);
        _declaredVariables = declared;
    }

    private string VariableBindingDiagnostic =>
        _readPassVariables.Count == 0 && !_hasPrintNumberCapture && _printVariables.Count <= 1 && _textTemporaries.Count == 0
            ? "Print-time counter binding" : "Report variable binding";

    private void ValidateVariableDirectory() {
        if (_declaredVariables is not { } declared) return;
        var expected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var names in _readPassVariables.Values) {
            foreach (var entry in names) Check(entry.Key, entry.Value);
        }
        foreach (string temporary in _printNumberTemporaries) Check(temporary, CrystalSavedFieldType.Number);
        foreach (var entry in _printVariables) Check(entry.Key, entry.Value);
        foreach (string variable in _textTemporaries) Check(variable, CrystalSavedFieldType.String);
        if (SharedNumberName is not null) {
            Require(expected.Count == 0, VariableBindingDiagnostic);
            Check(SharedNumberName, CrystalSavedFieldType.Number);
        }
        Require(expected.Count == declared.Count, VariableBindingDiagnostic);

        void Check(string name, CrystalSavedFieldType type) =>
            Require(expected.Add(name) && declared.TryGetValue(name, out var actual) && actual == type, VariableBindingDiagnostic);
    }
}
