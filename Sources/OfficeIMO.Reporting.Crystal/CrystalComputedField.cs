using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalComputedField(string Name, CrystalSavedFieldType Type, ReportExpression? Expression,
    string? UnavailableReason = null) {
    internal CrystalMissingFormulaField? MissingField { get; init; }
    internal CrystalDeclarativeFormula? OrderedNumber { get; init; }
    internal bool IsPrintCounter => OrderedNumber?.Definition is ReportExpressionDefinition.DetailRecordNumber;
}

internal sealed record CrystalMissingFormulaField(string Name, int Depth = 1,
    CrystalDeclarativeFormula.PrintFields PrintUsage = CrystalDeclarativeFormula.PrintFields.None, bool IsInteger = false) {
    internal string Reason => Name.StartsWith("?", StringComparison.Ordinal)
        ? $"The formula depends on parameter '{Name}', which is absent from the report."
        : $"The formula depends on database field '{Name}', which is absent from the report dataset.";
}
