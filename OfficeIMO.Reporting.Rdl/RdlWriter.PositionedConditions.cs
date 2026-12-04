using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private bool _positionedComparesText;

    private XElement? PositionedTextVisibility(ReportTextItem text, PositionedBinding binding, PositionedScope scope, string location) {
        if (text.TextConditions is not { } conditions) return null;
        if (conditions.SuppressIfZero) throw UnsupportedTextCondition(location);

        string fallback = conditions.SuppressedByDefault ? "True" : "False";
        string? hidden = conditions.Suppress switch {
            null => conditions.SuppressedByDefault ? "true" : null,
            { Definition: ReportExpressionDefinition.Comparison comparison } =>
                "=" + WritePositionedComparison(comparison, binding, scope, location, fallback, "True", "False"),
            _ => throw UnsupportedTextCondition(location)
        };
        return hidden is null ? null : new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", hidden));
    }

    private string? PositionedConditionalColor(ReportTextItem text, string? foreground, PositionedBinding binding,
        PositionedScope scope, string location) {
        if (text.TextConditions?.TextColor is not { } expression) return foreground;
        if (text.CurrencyHighlights is not null || expression.Definition is not ReportExpressionDefinition.ConditionalColor color) {
            throw UnsupportedTextCondition(location);
        }
        return "=" + WritePositionedComparison(color.Condition, binding, scope, location,
            VbString(foreground ?? "#000000"), VbString(Color(color.TrueRgb)), VbString(Color(color.FalseRgb)));
    }

    private string WritePositionedComparison(ReportExpressionDefinition.Comparison comparison, PositionedBinding binding,
        PositionedScope scope, string location, string fallback, string whenTrue, string whenFalse) {
        var (left, nullableLeft) = PositionedComparisonValue(comparison.Left, comparison.IsOrdinalText, binding, scope, location);
        var (right, nullableRight) = PositionedComparisonValue(comparison.Right, comparison.IsOrdinalText, binding, scope, location);
        string operation = comparison.Operator switch {
            ReportComparisonOperator.Equal => "=",
            ReportComparisonOperator.NotEqual => "<>",
            ReportComparisonOperator.LessThan => "<",
            ReportComparisonOperator.LessThanOrEqual => "<=",
            ReportComparisonOperator.GreaterThan => ">",
            ReportComparisonOperator.GreaterThanOrEqual => ">=",
            _ => throw UnsupportedTextCondition(location)
        };
        string predicate = comparison.IsOrdinalText
            ? $"System.String.CompareOrdinal(CStr({left}), CStr({right})) {operation} 0"
            : $"CDate({left}) {operation} CDate({right})";
        string expression = $"If({predicate}, {whenTrue}, {whenFalse})";
        if (nullableRight) expression = $"If(IsNothing({right}), {fallback}, {expression})";
        if (nullableLeft) expression = $"If(IsNothing({left}), {fallback}, {expression})";
        return expression;
    }

    private (string Value, bool IsNullable) PositionedComparisonValue(ReportExpressionDefinition operand, bool isOrdinalText,
        PositionedBinding binding, PositionedScope scope, string location) {
        switch (operand) {
            case ReportExpressionDefinition.FormulaField field when scope == PositionedScope.Detail:
                Type expected = isOrdinalText ? typeof(string) : typeof(DateTime);
                if (binding.Dataset.FieldTypes?.TryGetValue(field.Name, out Type? actual) != true || actual != expected) {
                    throw UnsupportedTextCondition(location);
                }
                _positionedComparesText |= isOrdinalText;
                return (FieldValue(binding, field.Name), true);
            case ReportExpressionDefinition.Literal text when isOrdinalText:
                return (VbString(text.Text), false);
            case ReportExpressionDefinition.DateParameter parameter when !isOrdinalText:
                return (PositionedDateParameter(binding, parameter.Name), false);
            case ReportExpressionDefinition.CalendarDate date when !isOrdinalText:
                return (PositionedCalendarDate(date.Value), false);
            default:
                throw UnsupportedTextCondition(location);
        }
    }

    private static string PositionedDateParameter(PositionedBinding binding, string parameter) =>
        $"CDate({ParameterValue(binding, parameter)}).Date";

    private static string PositionedCalendarDate(DateTime date) =>
        FormattableString.Invariant($"New System.DateTime({date.Year}, {date.Month}, {date.Day})");

    private static ReportException UnsupportedTextCondition(string location) =>
        new("RDL_EXPORT_CRYSTAL_TEXT_CONDITIONS", location, "The Crystal text property condition or its scope has no qualified RDL translation.");
}
