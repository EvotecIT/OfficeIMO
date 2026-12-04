using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalComputedField(string Name, CrystalSavedFieldType Type, ReportExpression? Expression,
    string? UnavailableReason = null);
