using System.Globalization;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private sealed record GroupBinding(CrystalOrder Key, int Offset, (string Name, int Pool, int Index) Field,
        int Label, int Order, int Top, CrystalRecordReader? Options, int? Matrix, int? ReportLevel, bool StandardOrder = false);

    private readonly List<(int Offset, int Index, string Name)> _groupRuns = [];
    private int _labelCount;
    private int _formulaCount;
    private readonly Dictionary<int, (int Offset, int Scope, int Level, int Length, bool Deferred)> _labels = [];
    private readonly Dictionary<int, CrystalFormula> _orderFormulas = [];
    private readonly List<GroupBinding> _groupBindings = [];
    private readonly List<(int Offset, (string Name, int Pool, int Index) Field)> _fieldBindings = [];

    private void ReadMatrixOrder(CrystalRecordReader record, int offset, List<CrystalOrder> keys, MatrixTemplate template) {
        var declaration = CrystalReportProgram.ReadAxisDeclaration(record, _major == 11, _major == 14,
            template.Grouped, Reference, r => budget.Text(r));
        if (declaration is null) return;
        var (field, interval, label, order) = declaration.Value;
        budget.Claim();
        var key = new CrystalOrder(field.Name, false,
            interval switch { 4 => CrystalGroupInterval.Month, 5 => CrystalGroupInterval.Quarter, 7 => CrystalGroupInterval.Year, _ => null }) {
            Binding = (field.Pool, field.Index),
            Name = label.Name,
            Axis = label.Name.StartsWith("Row #", StringComparison.Ordinal) ? CrystalGroupAxis.Row
                : label.Name.StartsWith("Column #", StringComparison.Ordinal) ? CrystalGroupAxis.Column : null,
            OrderFormula = order.Name
        };
        keys.Add(key);
        if (key.Axis is null || field.Pool != 0 || field.Name.Length == 0 || field.Index == 0xffff
            || label.Pool != 4 || order.Pool != 1) Unknown(offset);
        _groupBindings.Add(new GroupBinding(key, offset, field, label.Index, order.Index, 0, null, template.Key, null));
    }

    private bool BindGroupNames() {
        bool parentKey = false;
        bool calendarWeek = false;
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
                    || !CrystalRecordReader.MatchesName(binding.Key.OrderFormula, "@", order.Name);
                var field = binding.Field.Pool == 0 ? Resolve(binding.Field) : null;
                if (binding.Options is { } options) {
                    var instance = field?.Type == CrystalSavedFieldType.Int32 && binding.ReportLevel == 0
                        && _major == 14 && binding.Top == 0 && options.Remaining != 71 ? field : null;
                    binding.Key.Parent = CrystalReportProgram.ReadGroupOptions(options, binding.Top,
                        options.Remaining == 71, Reference, instance, Resolve);
                }
                if (unresolved) Unknown(binding.Offset);
                // The short date selector depends on a weekly child of a text group.
                // Qualify both report keys, including the field used by each order formula.
                else if (_major == 14 && _groups.Count == 2 && binding.ReportLevel is int level && binding.StandardOrder
                    && _orderFormulas[binding.Order].Operands is { Count: 1 } operands && operands[0] == binding.Field) {
                    if (level == 0) parentKey = field?.Type == CrystalSavedFieldType.String && binding.Key.Interval is null;
                    else calendarWeek = parentKey && field?.Type == CrystalSavedFieldType.DateTime && binding.Key.Interval == CrystalGroupInterval.Week;
                }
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

        return calendarWeek;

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
            CrystalGroupAxis? axis = binding.Key.Axis;
            int direction = axis == CrystalGroupAxis.Row ? 1 : 2;
            return axis is CrystalGroupAxis.Row or CrystalGroupAxis.Column && key != 0 && scope == ((direction << 8) | key)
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
