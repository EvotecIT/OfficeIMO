namespace OfficeIMO.Reporting.Model;

/// <summary>Optional evaluated text properties with authored defaults for absent results.</summary>
internal sealed record ReportTextConditions(ReportExpression? Suppress, ReportExpression? TextColor,
    bool SuppressedByDefault = false, bool SuppressIfZero = false) {
    internal bool SuppressionUsesCurrentField => SuppressIfZero || Suppress?.DependsOnCurrentField == true;
}
