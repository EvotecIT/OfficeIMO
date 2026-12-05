using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private static bool MaySuppressSection(ReportPositionedBandItem band) => band.SectionSuppression?.Definition switch {
        ReportExpressionDefinition.BooleanLiteral value => value.Value,
        ReportExpressionDefinition.Comparison { Kind: ReportComparisonKind.Boolean, Operator: ReportComparisonOperator.Equal,
            Left: ReportExpressionDefinition.BooleanLiteral left, Right: ReportExpressionDefinition.BooleanLiteral right } =>
            left.Value == right.Value,
        ReportExpressionDefinition.Comparison { Kind: ReportComparisonKind.Boolean, Operator: ReportComparisonOperator.NotEqual,
            Left: ReportExpressionDefinition.BooleanLiteral left, Right: ReportExpressionDefinition.BooleanLiteral right } =>
            left.Value != right.Value,
        _ => band.HasSectionSuppression
    };

    private XElement WriteSectionVisibility(ReportPositionedBandItem band, PositionedBinding binding, PositionedScope scope,
        string location) {
        string fallback = band.SectionSuppressedByDefault ? "True" : "False";
        string hidden = band.SectionSuppression switch {
            null => band.SectionSuppressedByDefault ? "true" : "false",
            { DependsOnPage: false, Definition: ReportExpressionDefinition.BooleanLiteral value } => value.Value ? "true" : "false",
            { DependsOnPage: false, Definition: ReportExpressionDefinition.Comparison comparison } =>
                "=" + WritePositionedComparison(comparison, binding, scope, location, fallback,
                    "True", "False", sectionVisibility: true),
            _ => throw UnsupportedSectionVisibility(location)
        };
        return new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", hidden));
    }

    private XElement? PositionedTextVisibility(ReportTextItem text, XElement[] values, PositionedBinding binding,
        PositionedScope scope, string location) {
        if (text.TextConditions is not { } conditions) return null;

        string fallback = conditions.SuppressedByDefault ? "True" : "False";
        string? hidden = conditions.SuppressIfZero
            ? PositionedZeroVisibility(text, values, conditions, binding, location)
            : conditions.Suppress switch {
                null => conditions.SuppressedByDefault ? "true" : null,
                { Definition: ReportExpressionDefinition.Comparison comparison } =>
                    "=" + WritePositionedComparison(comparison, binding, scope, location, fallback, "True", "False"),
                _ => throw UnsupportedTextCondition(location)
            };
        return hidden is null ? null : new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", hidden));
    }

    private static string PositionedZeroVisibility(ReportTextItem text, XElement[] values, ReportTextConditions conditions,
        PositionedBinding binding, string location) {
        if (conditions.Suppress is not null) throw UnsupportedTextCondition(location);
        return "=" + PositionedIsZero(text, values, binding, location, conditions.SuppressedByDefault);
    }

    private static string PositionedIsZero(ReportTextItem text, XElement[] values, PositionedBinding binding, string location,
        bool treatNullAsZero = false) {
        if (text.Runs.Count != 1 || text.Runs[0].DependsOnPage ||
            !values[0].Value.StartsWith("=", StringComparison.Ordinal)) {
            throw UnsupportedTextCondition(location);
        }
        Type? FieldType(string field) =>
            binding.Dataset.FieldTypes?.TryGetValue(field, out Type? type) == true ? type : null;
        Type? valueType = text.Runs[0].Definition switch {
            ReportExpressionDefinition.Field field => FieldType(field.Name),
            ReportExpressionDefinition.NonNegativeIntegerField => typeof(int),
            ReportExpressionDefinition.ScaledNumber or ReportExpressionDefinition.CharacterCount => typeof(double),
            ReportExpressionDefinition.Sum sum => FieldType(sum.FieldName) == typeof(double) ? typeof(double) : typeof(decimal),
            _ => null
        };
        string zero;
        if (valueType == typeof(short)) zero = "CShort(0)";
        else if (valueType == typeof(int)) zero = "0I";
        else if (valueType == typeof(decimal)) zero = "0D";
        else if (valueType == typeof(double)) zero = "0R";
        else throw UnsupportedTextCondition(location);

        string value = $"CObj({values[0].Value.Substring(1)})";
        string boxedZero = $"CObj({zero})";
        // Boxed equality preserves the numeric type. The two-argument If handles Nothing without re-evaluating the field.
        if (treatNullAsZero) value = $"If({value}, {boxedZero})";
        return $"System.Object.Equals({value}, {boxedZero})";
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
        PositionedScope scope, string location, string fallback, string whenTrue, string whenFalse, bool sectionVisibility = false) {
        int remainingComparisons = 128;
        var nullableFields = new List<string>();
        string? pageRecordSource = null;
        string predicate = WritePredicate(comparison);
        string expression = $"If({predicate}, {whenTrue}, {whenFalse})";
        if (pageRecordSource is not null) {
            // A physical page expression can contain only one ReportItems reference, even to the same textbox.
            return $"(Function(recordValue As Object) If(IsNothing(recordValue), {fallback}, {expression}))({pageRecordSource})";
        }
        for (int i = nullableFields.Count - 1; i >= 0; i--) {
            expression = $"If(IsNothing({nullableFields[i]}), {fallback}, {expression})";
        }
        return expression;

        string WritePredicate(ReportExpressionDefinition.Comparison condition) {
            _token.ThrowIfCancellationRequested();
            if (remainingComparisons-- == 0) {
                throw new ReportException("RDL_EXPORT_LIMIT", location, "The Crystal condition exceeds the RDL expression limit.");
            }
            string left = WriteOperand(condition.Left, condition.Kind);
            string right = WriteOperand(condition.Right, condition.Kind);
            string operation = condition.Operator switch {
                ReportComparisonOperator.Equal => "=",
                ReportComparisonOperator.NotEqual => "<>",
                ReportComparisonOperator.LessThan => "<",
                ReportComparisonOperator.LessThanOrEqual => "<=",
                ReportComparisonOperator.GreaterThan => ">",
                ReportComparisonOperator.GreaterThanOrEqual => ">=",
                _ => throw Unsupported()
            };
            return condition.Kind switch {
                ReportComparisonKind.OrdinalText => $"System.String.CompareOrdinal(CStr({left}), CStr({right})) {operation} 0",
                ReportComparisonKind.Date => $"CDate({left}) {operation} CDate({right})",
                ReportComparisonKind.Number => $"CDbl({left}) {operation} CDbl({right})",
                ReportComparisonKind.Boolean => $"{left} {operation} {right}",
                _ => throw Unsupported()
            };
        }

        string WriteOperand(ReportExpressionDefinition operand, ReportComparisonKind kind) {
            switch (operand) {
                case ReportExpressionDefinition.FormulaField field when
                        (scope == PositionedScope.Detail || (sectionVisibility && scope == PositionedScope.PageFirstRecord))
                        && kind is ReportComparisonKind.OrdinalText or ReportComparisonKind.Date:
                    Type expected = kind == ReportComparisonKind.OrdinalText ? typeof(string) : typeof(DateTime);
                    if (binding.Dataset.FieldTypes?.TryGetValue(field.Name, out Type? actual) != true || actual != expected) {
                        throw Unsupported();
                    }
                    _positionedHasTextLengthLimit |= kind == ReportComparisonKind.OrdinalText;
                    if (scope == PositionedScope.PageFirstRecord) {
                        string source = PositionedPageField(binding, field.Name, scope);
                        if (pageRecordSource is not null && pageRecordSource != source) throw Unsupported();
                        pageRecordSource = source;
                        return "recordValue";
                    }
                    string value = FieldValue(binding, field.Name);
                    nullableFields.Add(value);
                    return value;
                case ReportExpressionDefinition.Literal text when kind == ReportComparisonKind.OrdinalText:
                    return VbString(text.Text);
                case ReportExpressionDefinition.DateParameter parameter when kind == ReportComparisonKind.Date:
                    return PositionedDateParameter(binding, parameter.Name);
                case ReportExpressionDefinition.CalendarDate date when kind == ReportComparisonKind.Date:
                    return PositionedCalendarDate(date.Value);
                case ReportExpressionDefinition.NumberParameter parameter when kind == ReportComparisonKind.Number:
                    return ParameterValue(binding, parameter.Name);
                case ReportExpressionDefinition.IntegerLiteral number when kind == ReportComparisonKind.Number:
                    return number.Value.ToString(CultureInfo.InvariantCulture);
                case ReportExpressionDefinition.BooleanLiteral boolean when kind == ReportComparisonKind.Boolean:
                    return boolean.Value ? "True" : "False";
                case ReportExpressionDefinition.Comparison nested when kind == ReportComparisonKind.Boolean:
                    return "(" + WritePredicate(nested) + ")";
                default:
                    throw Unsupported();
            }
        }

        ReportException Unsupported() => sectionVisibility
            ? UnsupportedSectionVisibility(location)
            : UnsupportedTextCondition(location);
    }

    private static string PositionedDateParameter(PositionedBinding binding, string parameter) =>
        $"CDate({ParameterValue(binding, parameter)}).Date";

    private static string PositionedCalendarDate(DateTime date) =>
        FormattableString.Invariant($"New System.DateTime({date.Year}, {date.Month}, {date.Day})");

    private static ReportException UnsupportedTextCondition(string location) =>
        new("RDL_EXPORT_CRYSTAL_TEXT_CONDITIONS", location, "The Crystal text property condition or its scope has no qualified RDL translation.");

    private static ReportException UnsupportedSectionVisibility(string location) =>
        new("RDL_EXPORT_CRYSTAL_SECTION_VISIBILITY", location,
            "The Crystal section suppression formula has no qualified RDL translation in this scope.");
}
