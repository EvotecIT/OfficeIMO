namespace OfficeIMO.Reporting.Model;

/// <summary>First matching inclusive threshold determines both colors.</summary>
internal sealed class ReportNumericHighlights(IEnumerable<ReportNumericHighlight> rules) {
    internal IReadOnlyList<ReportNumericHighlight> Rules { get; } = Array.AsReadOnly(rules.ToArray());

    internal ReportTextAppearance Apply(object? value, ReportTextAppearance appearance, ReportScope scope, CancellationToken token) {
        if (value is null or DBNull) return appearance;
        foreach (var rule in Rules) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            // Number fields use binary floating point. Converting the field to decimal can
            // round a nearby value onto the boundary or overflow for large magnitudes.
            int order = value switch {
                double number when !double.IsNaN(number) && !double.IsInfinity(number) => number.CompareTo((double)rule.Threshold),
                decimal amount => amount.CompareTo(rule.Threshold),
                short small => ((decimal)small).CompareTo(rule.Threshold),
                int integer => ((decimal)integer).CompareTo(rule.Threshold),
                _ => throw new ReportException("REPORT_HIGHLIGHT_VALUE", "Field", "Numeric highlights require a finite numeric value.")
            };
            if (rule.AtMost ? order <= 0 : order >= 0) {
                return appearance with { TextRgb = rule.TextRgb, BackgroundRgb = rule.BackgroundRgb ?? appearance.BackgroundRgb };
            }
        }
        return appearance;
    }
}

internal readonly record struct ReportNumericHighlight(bool AtMost, decimal Threshold, int TextRgb, int? BackgroundRgb);
