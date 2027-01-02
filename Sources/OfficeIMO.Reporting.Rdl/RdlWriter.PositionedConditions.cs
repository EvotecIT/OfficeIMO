using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Internal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    // Leave room for the renderer's generated code around a single Visual Basic source line.
    private const int MaxPositionedExpressionLength = 60_000;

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
        string location, string? blank = null) {
        string fallback = band.SectionSuppressedByDefault ? "True" : "False";
        string hidden = band.SectionSuppression switch {
            null => band.SectionSuppressedByDefault ? "true" : "false",
            { DependsOnPage: false, Definition: ReportExpressionDefinition.BooleanLiteral value } => value.Value ? "true" : "false",
            { DependsOnPage: true, Definition: { } pageCondition } when scope == PositionedScope.Page &&
                pageCondition is ReportExpressionDefinition.Comparison or ReportExpressionDefinition.LogicalCondition
                    or ReportExpressionDefinition.LogicalNegation =>
                "=" + WritePositionedScalarFormula(pageCondition, binding, scope, location, fallback),
            { DependsOnPage: false, Definition: { } condition } when _packageChildren is not null &&
                scope is PositionedScope.Detail or PositionedScope.ReportLastRecord && band.Items.Any(item => item is ReportSubreportItem) =>
                "=" + WritePositionedScalarFormula(condition, binding, scope, location, fallback),
            { DependsOnPage: false, Definition: { } condition } when
                scope is PositionedScope.Report or PositionedScope.Detail or PositionedScope.ReportLastRecord
                    or PositionedScope.Page or PositionedScope.PageFirstRecord
                    && RequiresScalarCondition(condition, location) =>
                "=" + WritePositionedScalarFormula(condition, binding, scope, location, fallback),
            { DependsOnPage: false, Definition: ReportExpressionDefinition.Comparison comparison } =>
                "=" + WritePositionedComparison(comparison, binding, scope, location, fallback,
                    "True", "False", sectionVisibility: true),
            { DependsOnPage: false, Definition: ReportExpressionDefinition.LogicalCondition condition }
                when scope is PositionedScope.Detail or PositionedScope.ReportLastRecord =>
                WriteScopedSectionCondition(condition, binding, scope, location, fallback),
            _ => throw UnsupportedSectionVisibility(location)
        };
        if (blank is not null) {
            hidden = (hidden, blank) switch {
                ("true", _) or (_, "True") => "true",
                ("false", _) => "=" + blank,
                _ => $"=({hidden.Substring(1)}) OrElse ({blank})"
            };
        }
        return new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", LimitSectionVisibilityExpression(hidden, location)));
    }

    private bool RequiresScalarCondition(ReportExpressionDefinition condition, string location) {
        var visited = new HashSet<ReportExpressionDefinition>(OfficeReferenceEqualityComparer<ReportExpressionDefinition>.Instance);
        return Visit(condition);

        bool Visit(ReportExpressionDefinition node) {
            _token.ThrowIfCancellationRequested();
            if (!visited.Add(node)) return false;
            if (visited.Count > MaxPositionedScalarNodes) throw ConditionLimit(location);
            return node is ReportExpressionDefinition.LogicalNegation or ReportExpressionDefinition.ConditionalBoolean
                or ReportExpressionDefinition.SelectCase || PositionedScalarChildren(node).Any(Visit);
        }
    }

    private string WriteScopedSectionCondition(ReportExpressionDefinition.LogicalCondition condition, PositionedBinding binding,
        PositionedScope scope, string location, string fallback) {
        const string noResult = "CType(Nothing, Object)";
        int remaining = 128;
        string value = WriteResult(condition);
        return $"=(Function(result As Object) If(IsNothing(result), {fallback}, CBool(result)))({value})";

        string WriteResult(ReportExpressionDefinition operand) {
            _token.ThrowIfCancellationRequested();
            if (operand is ReportExpressionDefinition.Comparison comparison) {
                string predicate = WritePositionedComparison(comparison, binding, scope, location, noResult,
                    "CObj(True)", "CObj(False)", sectionVisibility: true, spendComparison: SpendCondition);
                return LimitSectionVisibilityExpression(predicate, location);
            }
            if (operand is not ReportExpressionDefinition.LogicalCondition group) throw UnsupportedSectionVisibility(location);

            SpendCondition();
            string stop = group.StopOn ? "CObj(True)" : "CObj(False)";
            string expression = WriteResult(group.Terms[group.Terms.Count - 1]);
            for (int i = group.Terms.Count - 2; i >= 0; i--) {
                string term = WriteResult(group.Terms[i]);
                // Nothing terminates Crystal's evaluation. A conclusive operand skips all later operands.
                string name = "term" + remaining.ToString(CultureInfo.InvariantCulture);
                expression = LimitSectionVisibilityExpression(
                    $"(Function({name} As Object) If(IsNothing({name}), {noResult}, If(System.Object.Equals({name}, {stop}), {stop}, {expression})))({term})",
                    location);
            }
            return expression;
        }

        void SpendCondition() {
            if (remaining-- == 0) throw ConditionLimit(location);
        }
    }

    private static string LimitSectionVisibilityExpression(string expression, string location) =>
        expression.Length <= MaxPositionedExpressionLength ? expression : throw ConditionLimit(location);

    private static ReportException ConditionLimit(string location) =>
        new("RDL_EXPORT_LIMIT", location, "The Crystal condition exceeds the RDL expression limit.");

    private XElement? PositionedTextVisibility(ReportTextItem text, XElement[] values, PositionedBinding binding,
        PositionedScope scope, string location) {
        if (text.TextConditions is not { } conditions) return null;

        string fallback = conditions.SuppressedByDefault ? "True" : "False";
        string? hidden = conditions.Suppress switch {
            { DependsOnCurrentField: true, Definition: ReportExpressionDefinition.Comparison {
                Kind: ReportComparisonKind.Number or ReportComparisonKind.Decimal, Operator: ReportComparisonOperator.Equal
            } comparison } when (ComparesWithZero(comparison.Left, comparison.Right) || ComparesWithZero(comparison.Right, comparison.Left))
                && PositionedIsZero(text, values, binding, conditions.SuppressedByDefault) is { } zero => "=" + zero,
            null => conditions.SuppressedByDefault ? "true" : null,
            { DependsOnPage: false, Definition: ReportExpressionDefinition.Comparison or ReportExpressionDefinition.LogicalCondition or
                ReportExpressionDefinition.IsNull or ReportExpressionDefinition.BooleanLiteral
                or ReportExpressionDefinition.LogicalNegation }
                when IsPositionedPageScope(scope) && !conditions.SuppressionUsesCurrentField =>
                "=" + WritePositionedScalarFormula(conditions.Suppress.Definition, binding, scope, location, fallback),
            { DependsOnPage: false, DependsOnCurrentField: true, Definition: { } condition }
                when scope is PositionedScope.Detail or PositionedScope.ReportLastRecord && values.Length == 1 &&
                    values[0].Value.StartsWith("=", StringComparison.Ordinal) =>
                "=" + WritePositionedScalarFormula(condition, binding, scope, location, fallback,
                    currentValue: values[0].Value.Substring(1)),
            { DependsOnPage: false, Definition: ReportExpressionDefinition.LogicalCondition or ReportExpressionDefinition.IsNull
                or ReportExpressionDefinition.LogicalNegation }
                when scope is PositionedScope.Report or PositionedScope.Detail or PositionedScope.ReportLastRecord =>
                "=" + WritePositionedScalarFormula(conditions.Suppress.Definition, binding, scope, location, fallback),
            { DependsOnPage: false, Definition: ReportExpressionDefinition.Comparison {
                Kind: ReportComparisonKind.Number or ReportComparisonKind.Boolean } comparison } =>
                "=" + WritePositionedNumericTextComparison(comparison, binding, scope, location, fallback),
            { Definition: ReportExpressionDefinition.Comparison comparison } =>
                "=" + WritePositionedComparison(comparison, binding, scope, location, fallback, "True", "False"),
            _ => throw UnsupportedTextCondition(location)
        };
        return hidden is null ? null : new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", hidden));
    }

    private string WritePositionedNumericTextComparison(ReportExpressionDefinition.Comparison comparison, PositionedBinding binding,
        PositionedScope scope, string location, string fallback) {
        if (scope == PositionedScope.ReportLastRecord) {
            return WritePositionedScalarFormula(comparison, binding, scope, location, fallback);
        }
        try {
            return WritePositionedComparison(comparison, binding, scope, location, fallback, "True", "False");
        } catch (ReportException exception) when (exception.Code == "RDL_EXPORT_CRYSTAL_TEXT_CONDITIONS" &&
            scope is PositionedScope.Report or PositionedScope.Detail) {
            return WritePositionedScalarFormula(comparison, binding, scope, location, fallback);
        }
    }

    // A boxed comparison preserves the declared field type and the authored null fallback.
    private static bool ComparesWithZero(ReportExpressionDefinition field, ReportExpressionDefinition value) =>
        field is ReportExpressionDefinition.CurrentNumber or ReportExpressionDefinition.CurrentCurrency &&
        value is ReportExpressionDefinition.IntegerLiteral { Value: 0 } or ReportExpressionDefinition.NumberLiteral { Value: 0 }
            or ReportExpressionDefinition.CurrencyLiteral { Value: 0 };

    private static string? PositionedIsZero(ReportTextItem text, XElement[] values, PositionedBinding binding,
        bool treatNullAsZero = false) {
        if (text.Runs.Count != 1 || text.Runs[0].DependsOnPage ||
            !values[0].Value.StartsWith("=", StringComparison.Ordinal)) {
            return null;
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
        else return null;

        string value = $"CObj({values[0].Value.Substring(1)})";
        string boxedZero = $"CObj({zero})";
        // Boxed equality preserves the numeric type. The two-argument If handles Nothing without re-evaluating the field.
        if (treatNullAsZero) value = $"If({value}, {boxedZero})";
        return $"System.Object.Equals({value}, {boxedZero})";
    }

    private string? PositionedConditionalColor(ReportTextItem text, XElement[] values, string? foreground,
        PositionedBinding binding, PositionedScope scope, string location) {
        if (text.TextConditions?.TextColor is not { } expression) return foreground;
        if (text.NumericHighlights is not null || expression.DependsOnPage) throw UnsupportedTextCondition(location);
        string fallback = foreground ?? "#000000";
        if (expression.Definition is ReportExpressionDefinition.ColorLiteral literal) return Attribute(literal.Rgb);
        var definition = expression.Definition;
        var body = definition is ReportExpressionDefinition.NumberBindings block ? block.Body : definition;
        if (body is not ReportExpressionDefinition.ConditionalColor color) throw UnsupportedTextCondition(location);
        string positive = Attribute(color.TrueRgb);
        string negative = Attribute(color.FalseRgb);
        string? current = null;
        if (expression.DependsOnCurrentField) {
            if (scope is not (PositionedScope.Detail or PositionedScope.ReportLastRecord) || values.Length != 1 ||
                !values[0].Value.StartsWith("=", StringComparison.Ordinal)) throw UnsupportedTextCondition(location);
            current = values[0].Value.Substring(1);
        }
        if (current is null && definition is not ReportExpressionDefinition.NumberBindings && color.Condition is ReportExpressionDefinition.Comparison comparison &&
            comparison.Kind is not (ReportComparisonKind.Number or ReportComparisonKind.Boolean) &&
            !RequiresScalarCondition(comparison, location)) {
            return "=" + WritePositionedComparison(comparison, binding, scope, location,
                VbString(fallback), VbString(positive), VbString(negative));
        }
        return "=" + WritePositionedScalarFormula(definition!, binding, scope, location,
            currentValue: current, colorFallbackExpression: VbString(fallback));

        string Attribute(int? value) => value switch {
            null => fallback,
            >= 0 and <= 0xffffff => Color(value.Value),
            _ => throw UnsupportedTextCondition(location)
        };
    }

    private string WritePositionedComparison(ReportExpressionDefinition.Comparison comparison, PositionedBinding binding,
        PositionedScope scope, string location, string fallback, string whenTrue, string whenFalse, bool sectionVisibility = false,
        Action? spendComparison = null) {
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
            if (spendComparison is not null) spendComparison();
            else if (remainingComparisons-- == 0) throw ConditionLimit(location);
            string left = WriteOperand(condition.Left, condition.Kind);
            string right = WriteOperand(condition.Right, condition.Kind);
            return FormatPositionedComparison(condition, left, right) ?? throw Unsupported();
        }

        string WriteOperand(ReportExpressionDefinition operand, ReportComparisonKind kind) {
            switch (operand) {
                case ReportExpressionDefinition.FormulaField field when
                        (scope is PositionedScope.Detail or PositionedScope.ReportLastRecord
                            || (sectionVisibility && scope == PositionedScope.PageFirstRecord))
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
                        return field.CalendarDay ? "CDate(recordValue).Date" : "recordValue";
                    }
                    string value = scope == PositionedScope.ReportLastRecord
                        ? PositionedReportFooterField(binding, field.Name) : FieldValue(binding, field.Name);
                    nullableFields.Add(value);
                    return field.CalendarDay ? $"CDate({value}).Date" : value;
                case ReportExpressionDefinition.Literal text when kind == ReportComparisonKind.OrdinalText:
                    return VbString(text.Text);
                case ReportExpressionDefinition.DateParameter parameter when kind == ReportComparisonKind.Date:
                    return PositionedDateParameter(binding, parameter.Name);
                case ReportExpressionDefinition.CalendarDate date when kind == ReportComparisonKind.Date:
                    return PositionedCalendarDate(date.Value);
                case ReportExpressionDefinition.NumberParameter parameter when kind == ReportComparisonKind.Number:
                    return ParameterValue(binding, parameter.Name);
                case ReportExpressionDefinition.Sum { InGroup: true } sum when kind == ReportComparisonKind.Decimal
                    && scope == PositionedScope.Group && binding.Dataset.FieldTypes?.TryGetValue(sum.FieldName, out Type? type) == true
                    && type == typeof(decimal):
                    return PositionedSum(sum, binding, scope);
                case ReportExpressionDefinition.IntegerLiteral number when kind is ReportComparisonKind.Number or ReportComparisonKind.Decimal:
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

    private static string? FormatPositionedComparison(ReportExpressionDefinition.Comparison comparison, string left, string right) =>
        FormatPositionedComparison(comparison.Operator, comparison.Kind, left, right);

    private static string? FormatPositionedComparison(ReportComparisonOperator comparison, ReportComparisonKind kind, string left, string right) {
        string? operation = comparison switch {
            ReportComparisonOperator.Equal => "=",
            ReportComparisonOperator.NotEqual => "<>",
            ReportComparisonOperator.LessThan => "<",
            ReportComparisonOperator.LessThanOrEqual => "<=",
            ReportComparisonOperator.GreaterThan => ">",
            ReportComparisonOperator.GreaterThanOrEqual => ">=",
            _ => null
        };
        return operation is null ? null : kind switch {
            ReportComparisonKind.OrdinalText => $"System.String.CompareOrdinal(CStr({left}), CStr({right})) {operation} 0",
            ReportComparisonKind.Date => $"CDate({left}) {operation} CDate({right})",
            ReportComparisonKind.Number => $"CDbl({left}) {operation} CDbl({right})",
            ReportComparisonKind.Decimal => $"CDec({left}) {operation} CDec({right})",
            ReportComparisonKind.Boolean => $"{left} {operation} {right}",
            _ => null
        };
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
