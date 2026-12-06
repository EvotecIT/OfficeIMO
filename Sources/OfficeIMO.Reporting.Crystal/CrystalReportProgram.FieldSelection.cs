using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private void ReadFieldSelection(string source, IReadOnlyList<(string Name, int Pool, int Index)> references) {
        Require(_include is null, "Duplicate record selection");
        var fields = new Dictionary<string, CrystalDeclarativeFormula.Operand>(StringComparer.OrdinalIgnoreCase);
        foreach (var reference in references) {
            var field = Resolve(reference);
            Require(field.Type is CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32 or CrystalSavedFieldType.String,
                "Record selection field type");
            Require(!fields.ContainsKey(field.Name), "Duplicate record selection field");
            fields.Add(field.Name, DeclarativeOperand(reference, _ => throw Unsupported("Record selection calculated field")));
        }

        var used = new HashSet<string>(fields.Comparer);
        var predicate = CrystalDeclarativeFormula.Compile("Record Selection", source, CrystalSavedFieldType.Boolean, (name, kind) => {
            if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !fields.TryGetValue(name, out var field)) {
                throw Unsupported("Unlisted record selection field");
            }
            used.Add(name);
            return field;
        });
        Require(used.Count == fields.Count, "Unused record selection field");
        if (predicate.RequiresPrintPass || predicate.Definition is not { } expression) {
            throw Unsupported("Record selection evaluation scope");
        }

        _include = (row, scope, token) => predicate.Evaluate(scope.WithRecord(row), token) is true;
        _selection = new ReportRecordSelection.RowPredicate(references[0].Name, expression);
    }
}
