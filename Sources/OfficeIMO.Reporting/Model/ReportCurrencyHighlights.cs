namespace OfficeIMO.Reporting.Model;

/// <summary>Ordered, inclusive currency thresholds for text color and optional background color.</summary>
internal sealed class ReportCurrencyHighlights(IEnumerable<ReportCurrencyHighlight> rules) {
    internal IReadOnlyList<ReportCurrencyHighlight> Rules { get; } = Array.AsReadOnly(rules.ToArray());

    internal ReportTextAppearance Apply(object? value, ReportTextAppearance appearance) {
        if (value is not decimal amount) return appearance;
        foreach (var rule in Rules) {
            if (rule.AtMost ? amount <= rule.Threshold : amount >= rule.Threshold) {
                return appearance with { TextRgb = rule.TextRgb, BackgroundRgb = rule.BackgroundRgb ?? appearance.BackgroundRgb };
            }
        }
        return appearance;
    }
}

internal readonly record struct ReportCurrencyHighlight(bool AtMost, decimal Threshold, int TextRgb, int? BackgroundRgb);
