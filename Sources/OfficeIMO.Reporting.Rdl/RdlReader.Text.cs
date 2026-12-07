using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Reporting.Serialization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlReader {
    private static readonly Regex FieldPattern = new(@"^Fields!([a-zA-Z_][a-zA-Z0-9_]*)\.Value$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex SumPattern = new("^Sum\\(\\s*Fields!([a-zA-Z_][a-zA-Z0-9_]*)\\.Value\\s*(?:,\\s*\"([^\"]+)\"\\s*)?\\)$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private ReportTextItem ReadTextbox(XElement element, double? cellWidth, double? cellHeight,
        string? dataset, IReadOnlyList<string> scopes, bool allowField) {
        Only(element, "Paragraphs", "Left", "Top", "Width", "Height", "CanGrow", "CanShrink", "Style");
        CheckEmptyStyle(element);
        if (HasTrueValue(element, "CanGrow") || HasTrueValue(element, "CanShrink")) {
            throw Unsupported(element);
        }

        XElement paragraphs = Required(element, "Paragraphs");
        Only(paragraphs, "Paragraph");
        XElement paragraph = Required(paragraphs, "Paragraph");
        Only(paragraph, "TextRuns", "Style");
        CheckEmptyStyle(paragraph);
        XElement textRuns = Required(paragraph, "TextRuns");
        Only(textRuns, "TextRun");
        var values = new List<ReportExpression>();
        double? fontSize = null;
        foreach (XElement run in textRuns.Elements(_ns + "TextRun")) {
            Only(run, "Value", "Style");
            double currentSize = 10;
            if (Optional(run, "Style") is { } style) {
                Only(style, "FontSize", "FontFamily");
                if (Optional(style, "FontFamily") is { Value: not "Arial" } family) {
                    throw Unsupported(family);
                }
                currentSize = Length(style, "FontSize", 10);
            }

            if (fontSize is not null && fontSize != currentSize) {
                throw Unsupported(run);
            }

            fontSize = currentSize;
            values.Add(ReadValue(Required(run, "Value"), dataset, scopes, allowField, allowAggregate: true));
        }

        return new ReportTextItem(Rectangle(element, cellWidth, cellHeight), values, fontSize ?? 10, ReportTextAlignment.NumericRight,
            name: element.Attribute("Name")?.Value);
    }

    private bool HasTrueValue(XElement element, string property) {
        XElement? setting = Optional(element, property);
        if (setting is null) {
            return false;
        }
        try {
            return XmlConvert.ToBoolean(setting.Value);
        } catch (FormatException) {
            throw Error(setting, "RDL_BOOLEAN", $"'{property}' must be an XML boolean.");
        }
    }

    private ReportExpression ReadValue(XElement element, string? dataset, IReadOnlyList<string> scopes,
        bool allowField, bool allowAggregate) {
        bool textboxValue = element.Name == _ns + "Value";
        string? mode = (string?)element.Attribute("EvaluationMode");
        string? dataType = (string?)element.Attribute("DataType");
        if (element.HasElements ||
            element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name.NamespaceName != DesignerNamespace &&
                (!textboxValue || (attribute.Name != "EvaluationMode" && attribute.Name != "DataType"))) ||
            mode is not (null or "Auto" or "Constant") || dataType is not (null or "String")) {
            throw Unsupported(element);
        }
        bool constant = textboxValue && mode == "Constant";
        return ReadExpression(element.Value, new ReportExpressionScope(_datasets, dataset, scopes, allowField, allowAggregate), constant,
            (code, message) => code == "RDL_UNSUPPORTED" ? Unsupported(element) : Error(element, code, message));
    }

    internal static string ExpressionLanguage(ReportExpression expression) => expression is RdlExpression
        ? "RDL"
        : throw ReportSerializationJson.Invalid("Expression", "The definition contains an expression outside the RDL profile.");

    internal static bool TryGetExportExpression(ReportExpression expression, out bool constant) {
        constant = expression is RdlExpression { IsLiteral: true } &&
            (expression.ForceLiteralSource || expression.Source.TrimStart().StartsWith("=", StringComparison.Ordinal));
        return expression is RdlExpression;
    }

    internal static ReportExpression ReadExchangeExpression(string language, string source, ReportExpressionScope scope, bool constant) {
        if (language != "RDL") throw ReportSerializationJson.Invalid("Expression", "The expression language is outside the RDL profile.");
        return ReadExpression(source, scope, constant, ReportSerializationJson.Invalid);
    }

    private static ReportExpression ReadExpression(string source, ReportExpressionScope context, bool constant,
        Func<string, string, ReportException> error) {
        if (constant || !source.StartsWith("=", StringComparison.Ordinal)) {
            return new RdlExpression(source, ExpressionKind.Literal, constant: constant);
        }

        string? dataset = context.Dataset;
        string expression = source.Substring(1).Trim();
        Match field = FieldPattern.Match(expression);
        if (field.Success && context.AllowField) {
            string name = field.Groups[1].Value;
            ValidateField(context.Datasets, dataset, name, error);
            return new RdlExpression(source, ExpressionKind.Field, name);
        }

        Match sum = SumPattern.Match(expression);
        if (sum.Success && context.AllowAggregate) {
            string name = sum.Groups[1].Value;
            string? scopeName = sum.Groups[2].Success ? sum.Groups[2].Value : null;
            if (scopeName is not null && context.Datasets.ContainsKey(scopeName)) {
                dataset = scopeName;
            } else if (scopeName is not null && !context.ContainingScopes.Contains(scopeName, StringComparer.Ordinal)) {
                throw error("RDL_SCOPE_UNKNOWN", $"Aggregate scope '{scopeName}' is not in scope.");
            }
            ValidateField(context.Datasets, dataset, name, error);
            return new RdlExpression(source, ExpressionKind.Sum, name, scopeName);
        }

        throw error("RDL_UNSUPPORTED", "The expression is outside the supported RDL profile.");
    }

    private static void ValidateField(IReadOnlyDictionary<string, ReportDataset> datasets, string? dataset, string field,
        Func<string, string, ReportException> error) {
        if (dataset is null || !datasets.TryGetValue(dataset, out ReportDataset? definition)
                || !definition.Fields.ContainsKey(field)) {
            throw error("RDL_FIELD_UNKNOWN", $"Field '{field}' is not declared in the expression's dataset.");
        }
    }

    private enum ExpressionKind { Literal, Field, Sum }

    private sealed class RdlExpression(
        string source, ExpressionKind kind, string? field = null, string? scopeName = null, bool constant = false)
        : ReportExpression(source) {
        internal bool IsLiteral => kind == ExpressionKind.Literal;
        internal override bool ForceLiteralSource => constant;

        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) => kind switch {
            // The field is checked against the dataset schema at load. A scope with no rows, such as a static cell
            // over an empty dataset, has no value to show, so the cell renders blank as it does in SSRS.
            ExpressionKind.Field => scope.Rows.Count == 0 ? null : ReportScope.Field(scope.Rows[0], field!),
            ExpressionKind.Sum => EvaluateSum(scope, cancellationToken),
            _ => Source,
        };

        private object? EvaluateSum(ReportScope scope, CancellationToken cancellationToken) {
            var rows = scope.AggregateRows(scopeName);
            return scope.CachedAggregate(this, rows, () => {
                scope.SpendWork(rows.Count);
                return Sum(rows, field!, cancellationToken);
            });
        }
    }

    /// <summary>
    /// Sums a field exactly where the values allow it. Integer values give a <see cref="long"/>; integer and
    /// <see cref="decimal"/> values give a <see cref="decimal"/>; integer and <see cref="double"/> or <see cref="float"/>
    /// values give a <see cref="double"/>. Mixing decimal with binary floating-point values is rejected, and a total
    /// outside the result type's range fails with RDL_SUM_OVERFLOW instead of wrapping or losing precision silently.
    /// </summary>
    private static object? Sum(IReadOnlyList<DataRow> rows, string field, CancellationToken cancellationToken) {
        decimal exactSum = 0;
        double floatingSum = 0;
        bool any = false;
        bool hasDecimal = false;
        bool hasFloating = false;
        foreach (DataRow row in rows) {
            cancellationToken.ThrowIfCancellationRequested();
            object? value = ReportScope.Field(row, field);
            if (value is null) {
                continue;
            }

            any = true;
            if (value is double or float) {
                if (hasDecimal) throw MixedNumericTypes(field);
                hasFloating = true;
                floatingSum += Convert.ToDouble(value, CultureInfo.InvariantCulture);
                if (double.IsInfinity(floatingSum) || double.IsNaN(floatingSum)) throw Overflow(field);
                continue;
            }

            decimal number = value switch {
                decimal exact => exact,
                byte or sbyte or short or ushort or int or uint or long or ulong => Convert.ToDecimal(value, CultureInfo.InvariantCulture),
                _ => throw new ReportException("RDL_SUM_TYPE", field, "Sum requires numeric field values.")
            };
            if (value is decimal) {
                if (hasFloating) throw MixedNumericTypes(field);
                hasDecimal = true;
            }
            try {
                exactSum += number;
            } catch (OverflowException exception) {
                throw Overflow(field, exception);
            }
        }

        if (!any) return null;
        if (hasDecimal) return exactSum;
        if (hasFloating) {
            double total = floatingSum + (double)exactSum;
            return double.IsInfinity(total) ? throw Overflow(field) : total;
        }
        return exactSum is >= long.MinValue and <= long.MaxValue ? (long)exactSum : throw Overflow(field);
    }

    private static ReportException Overflow(string field, Exception? inner = null) =>
        new("RDL_SUM_OVERFLOW", field, "An aggregate exceeds the range of its result type.", inner);

    private static ReportException MixedNumericTypes(string field) =>
        new("RDL_SUM_TYPE", field, "Sum requires one consistent numeric representation.");
}
