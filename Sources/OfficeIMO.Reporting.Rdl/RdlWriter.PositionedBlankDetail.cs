using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private static bool NeedsBlankDetailCondition(ReportPositionedBandItem band) =>
        band.SuppressesIfBlank && band.Items.All(item => item is ReportTextItem text &&
            (text.TextConditions is { SuppressedByDefault: true } or { Suppress: not null } or { SuppressIfZero: true } ||
                !PaintsWithoutData(text)));

    private static bool PaintsWithoutData(ReportTextItem text) =>
        text.Appearance.Frame || text.Appearance.BackgroundRgb is not null || text.Decoration != default ||
        text.DisplayText is null && text.Runs.Any(run => run.Definition is ReportExpressionDefinition.Literal { Text.Length: > 0 });

    private static string? WriteBlankDetailCondition(IReadOnlyList<string> objects, string location) {
        if (objects.Contains("False", StringComparer.Ordinal)) return null;
        return AndConditions(objects, location);
    }

    private string WriteBlankTextCondition(ReportTextItem text, XElement[] values, XElement? visibility, string? zero,
        string? background, string location) {
        string? hidden = visibility?.Element(_ns + "Hidden")?.Value;
        if (hidden == "true") return "True";
        if (PaintsWithoutData(text)) {
            return hidden is null ? "False" : hidden.Substring(1);
        }

        // Qualified Crystal number and date styles display a nonempty value unless zero display is disabled.
        // Test actual text length so a space still counts as content, as it does in the shared paginator.
        var terms = values.Where(value => value.Attribute("EvaluationMode") is null)
            .Select(value => $"System.String.IsNullOrEmpty(CStr({value.Value.Substring(1)}))").ToList();
        string empty = AndConditions(terms, location);
        if (zero is not null) empty = $"({zero}) OrElse ({empty})";
        if (background is not null) empty = $"IsNothing(CObj({background.Substring(1)})) AndAlso ({empty})";
        if (hidden is not null) empty = $"({hidden.Substring(1)}) OrElse ({empty})";
        return LimitSectionVisibilityExpression(empty, location);
    }

    private static string AndConditions(IEnumerable<string> conditions, string location) {
        var terms = conditions.Where(condition => condition != "True").ToArray();
        if (terms.Length == 0) return "True";
        if (terms.Sum(term => (long)term.Length + 11) - 9 > MaxPositionedExpressionLength) throw ConditionLimit(location);
        return "(" + string.Join(") AndAlso (", terms) + ")";
    }
}
