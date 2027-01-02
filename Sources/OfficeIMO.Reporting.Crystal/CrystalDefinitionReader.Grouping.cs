using System.Globalization;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private sealed record GroupBinding(CrystalOrder Key, int Offset, (string Name, int Pool, int Index) Field,
        int Label, int Order, int Top, CrystalRecordReader Options, int? Matrix, int? ReportLevel);

    private readonly List<(int Offset, int Index, string Name)> _groupRuns = [];
    private int _labelCount;
    private int _formulaCount;
    private readonly Dictionary<int, (int Offset, int Scope, int Level, int Length, bool Deferred)> _labels = [];
    private readonly Dictionary<int, CrystalFormula> _orderFormulas = [];
    private readonly List<GroupBinding> _groupBindings = [];
    private readonly List<(int Offset, (string Name, int Pool, int Index) Field)> _fieldBindings = [];

    private void BindGroupNames() {
        var bound = new HashSet<int>();
        var qualified = new Dictionary<int, CrystalDatabaseField>();
        // Group keys, independent sorts and running total triggers can
        // precede the database fields they reference.
        foreach (var item in _fieldBindings) {
            token.ThrowIfCancellationRequested();
            try {
                Resolve(item.Field);
            } catch (NotSupportedException) {
                Unknown(item.Offset);
            }
        }
        foreach (var binding in _groupBindings) {
            token.ThrowIfCancellationRequested();
            try {
                int slot = binding.Matrix is int key && _groupedMatrices.Contains(key)
                    ? CrystalCrossTabRecords.GroupedLabel(binding.Label, 4) : binding.Label;
                bool unresolved = !_labels.TryGetValue(slot, out var label) || !bound.Add(slot)
                    || !MatchesLabel(binding, label.Scope, label.Level, label.Length, label.Deferred)
                    || !_orderFormulas.TryGetValue(binding.Order, out var order)
                    || binding.Key.OrderFormula?.Length != order.Name.Length + 1
                    || binding.Key.OrderFormula != "@" + order.Name;
                var field = binding.Field.Pool == 0 ? Resolve(binding.Field) : null;
                var instance = field?.Type == CrystalSavedFieldType.Int32 && binding.ReportLevel == 0
                    && _major == 14 && binding.Top == 0 && binding.Options.Remaining != 71 ? field : null;
                binding.Key.Parent = CrystalReportProgram.ReadGroupOptions(binding.Options, binding.Top,
                    binding.Options.Remaining == 71, Reference, instance, Resolve);
                if (unresolved) Unknown(binding.Offset);
            } catch (Exception error) when (error is NotSupportedException or ReportException) {
                Unknown(binding.Offset);
            }
        }
        foreach (var run in _groupRuns) {
            token.ThrowIfCancellationRequested();
            if (!_labels.TryGetValue(run.Index, out var label) || label.Scope != 0 ||
                run.Name != CrystalReportProgram.GroupLabel(label.Level + 1) + " Name") Unknown(run.Offset);
        }
        foreach (var label in _labels) {
            token.ThrowIfCancellationRequested();
            if (!bound.Contains(label.Key)) Unknown(label.Value.Offset);
        }

        CrystalDatabaseField Resolve((string Name, int Pool, int Index) reference) {
            if (_missingField || reference.Pool != 0 || (uint)reference.Index >= (uint)_fields.Count
                || !_fields[reference.Index].MatchesQualifiedName(reference.Name)) throw new NotSupportedException();
            if (!qualified.TryGetValue(reference.Index, out var field)) {
                field = new CrystalDatabaseField(reference.Name, _fields[reference.Index].Type);
                qualified.Add(reference.Index, field);
            }
            if (field.Name != reference.Name) throw new NotSupportedException();
            return field;
        }
    }

    private bool MatchesLabel(GroupBinding binding, int scope, int level, int length, bool deferred) {
        string number = (level + 1).ToString(CultureInfo.InvariantCulture);
        if (binding.Matrix is int key) {
            string? axis = binding.Key.Axis;
            int direction = axis == "Row" ? 1 : 2;
            return axis is "Row" or "Column" && key != 0 && scope == ((direction << 8) | key)
                && binding.Key.Name == axis + " #" + number + " Name"
                && binding.Key.OrderFormula == "@" + axis + " #" + ((key << 8) + level + 1).ToString(CultureInfo.InvariantCulture) + " Order";
        }
        string name = CrystalReportProgram.GroupLabel(level + 1);
        if (binding.Key.Name != name + " Name") return false;
        if (binding.ReportLevel is int position) {
            return scope == 0 && level == position && binding.Key.OrderFormula == "@" + name + " Order";
        }
        return scope == 0x0300 && _major is 11 or 14 && level < byte.MaxValue
            && (deferred || _major == 14 && length == 64)
            && binding.Key.OrderFormula == "@Detail Value Grid #" + number + " Order";
    }
}
