using System.Data;
using System.Globalization;
using System.Numerics;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Reporting.Serialization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlReader {
    private static readonly Regex FieldPattern = new(@"^Fields!([a-zA-Z_][a-zA-Z0-9_]*)\.Value$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex AggregatePattern = new(
        @"^(?<operation>Sum|Avg|Count|CountDistinct|First|Last|Min|Max)\(\s*Fields!(?<field>[a-zA-Z_][a-zA-Z0-9_]*)\.Value\s*(?:,\s*""(?<scope>[^""]+)""\s*)?\)$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex CountRowsPattern = new(@"^CountRows\(\s*(?:""(?<scope>[^""]+)""\s*)?\)$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private ReportTextItem ReadTextbox(XElement element, double? cellWidth, double? cellHeight,
        string? dataset, IReadOnlyList<string> scopes, bool allowField) {
        Only(element, "Paragraphs", "Left", "Top", "Width", "Height", "CanGrow", "CanShrink", "Style");
        CheckEmptyStyle(element);
        bool grows = HasTrueValue(element, "CanGrow");
        if (HasTrueValue(element, "CanShrink")) {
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
            name: element.Attribute("Name")?.Value) { Grows = grows };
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

        Match aggregate = AggregatePattern.Match(expression);
        if (!aggregate.Success) aggregate = CountRowsPattern.Match(expression);
        if (aggregate.Success && context.AllowAggregate) {
            var operation = aggregate.Groups["operation"].Value.ToUpperInvariant() switch {
                "SUM" => ExpressionKind.Sum,
                "AVG" => ExpressionKind.Average,
                "COUNT" => ExpressionKind.Count,
                "COUNTDISTINCT" => ExpressionKind.CountDistinct,
                "MIN" => ExpressionKind.Minimum,
                "MAX" => ExpressionKind.Maximum,
                "FIRST" => ExpressionKind.First,
                "LAST" => ExpressionKind.Last,
                _ => ExpressionKind.CountRows
            };
            string name = aggregate.Groups["field"].Value;
            string? scopeName = aggregate.Groups["scope"].Success ? aggregate.Groups["scope"].Value : null;
            if (scopeName is not null && context.Datasets.ContainsKey(scopeName)) {
                dataset = scopeName;
            } else if (scopeName is not null && !context.ContainingScopes.Contains(scopeName, StringComparer.Ordinal)) {
                throw error("RDL_SCOPE_UNKNOWN", $"Aggregate scope '{scopeName}' is not in scope.");
            }
            if (operation != ExpressionKind.CountRows) ValidateField(context.Datasets, dataset, name, error);
            else if (dataset is null) throw error("RDL_SCOPE_UNKNOWN", "CountRows requires a dataset or containing scope.");
            return new RdlExpression(source, operation, name, scopeName);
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

    private enum ExpressionKind { Literal, Field, Sum, Average, Count, CountDistinct, CountRows, First, Last, Minimum, Maximum }

    private sealed class RdlExpression(
        string source, ExpressionKind kind, string? field = null, string? scopeName = null, bool constant = false)
        : ReportExpression(source) {
        internal override ReportExpressionDefinition? Definition => kind == ExpressionKind.Field
            ? new ReportExpressionDefinition.Field(@field!) : null;
        internal bool IsLiteral => kind == ExpressionKind.Literal;
        internal override bool ForceLiteralSource => constant;

        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) => kind switch {
            // The field is checked against the dataset schema at load. A scope with no rows, such as a static cell
            // over an empty dataset, has no value to show, so the cell renders blank as it does in SSRS.
            ExpressionKind.Field => scope.Rows.Count == 0 ? null : ReportScope.Field(scope.Rows[0], field!),
            ExpressionKind.Literal => Source,
            _ => EvaluateAggregate(scope, cancellationToken),
        };

        private object? EvaluateAggregate(ReportScope scope, CancellationToken cancellationToken) {
            var rows = scope.AggregateRows(scopeName);
            cancellationToken.ThrowIfCancellationRequested();
            if (kind == ExpressionKind.CountRows) return rows.Count;
            if (kind is ExpressionKind.First or ExpressionKind.Last) {
                return rows.Count == 0 ? null : ReportScope.Field(rows[kind == ExpressionKind.First ? 0 : rows.Count - 1], field!);
            }
            return scope.CachedAggregate(this, rows, () => {
                scope.SpendWork(rows.Count);
                return kind is ExpressionKind.Sum or ExpressionKind.Average
                    ? Sum(rows, field!, kind == ExpressionKind.Average, cancellationToken)
                    : CountOrExtremum(rows, field!, kind, cancellationToken);
            });
        }
    }

    private static object? CountOrExtremum(IReadOnlyList<DataRow> rows, string field, ExpressionKind kind, CancellationToken token) {
        object? best = null;
        int count = 0;
        var distinct = kind == ExpressionKind.CountDistinct ? new HashSet<object>() : null;
        Type? type = null;
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            var value = ReportScope.Field(row, field);
            if (value is null) continue;
            if (kind == ExpressionKind.Count) {
                count++;
                continue;
            }
            type ??= value.GetType();
            if (type != value.GetType() || (distinct is null && value is string or bool) ||
                value is double d && (double.IsInfinity(d) || double.IsNaN(d)) ||
                value is float f && (float.IsInfinity(f) || float.IsNaN(f))) {
                throw new ReportException("RDL_AGGREGATE_TYPE", field, "Supply one consistent type with finite numbers. Min and Max require numbers or dates.");
            }
            if (distinct is not null) distinct.Add(value);
            else if (best is null || (kind == ExpressionKind.Minimum
                ? ((IComparable)value).CompareTo(best) < 0 : ((IComparable)value).CompareTo(best) > 0)) best = value;
        }
        if (kind == ExpressionKind.Count) return count;
        return distinct is null ? best : distinct.Count;
    }

    /// <summary>
    /// Sums a field exactly where the values allow it. Integer values give a <see cref="long"/>; integer and
    /// <see cref="decimal"/> values give a <see cref="decimal"/>; integer and <see cref="double"/> or <see cref="float"/>
    /// values give a <see cref="double"/>. Mixing decimal with binary floating-point values is rejected, and a total
    /// outside the result type's range fails with RDL_SUM_OVERFLOW instead of wrapping or losing precision silently.
    /// </summary>
    private static object? Sum(IReadOnlyList<DataRow> rows, string field, bool average, CancellationToken cancellationToken) {
        decimal exactSum = 0;
        double floatingSum = 0;
        int count = 0;
        bool retryMean = false;
        bool hasDecimal = false;
        bool hasFloating = false;
        foreach (DataRow row in rows) {
            cancellationToken.ThrowIfCancellationRequested();
            object? value = ReportScope.Field(row, field);
            if (value is null) {
                continue;
            }

            count++;
            if (value is double or float) {
                if (hasDecimal) throw MixedNumericTypes(field);
                hasFloating = true;
                double operand = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                if (double.IsInfinity(operand) || double.IsNaN(operand)) throw Overflow(field);
                floatingSum += operand;
                if (double.IsInfinity(floatingSum)) {
                    if (!average) throw Overflow(field);
                    retryMean = true;
                }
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
                if (!retryMean) exactSum += number;
            } catch (OverflowException exception) {
                if (!average) throw Overflow(field, exception);
                retryMean = true;
            }
        }

        if (count == 0) return null;
        if (retryMean) return WideMean(rows, field, count, hasFloating, cancellationToken);
        if (hasDecimal) return average ? exactSum / count : exactSum;
        if (hasFloating) {
            double total = floatingSum + (double)exactSum;
            if (double.IsInfinity(total)) throw Overflow(field);
            return average ? total / count : total;
        }
        if (average) return (double)exactSum / count;
        return exactSum is >= long.MinValue and <= long.MaxValue ? (long)exactSum : throw Overflow(field);
    }

    // Retry only after overflow, once the denominator and all operand types are known.
    private static object WideMean(IReadOnlyList<DataRow> rows, string field, int count, bool floating, CancellationToken token) {
        double scaled = 0, correction = 0;
        BigInteger units = 0;
        foreach (DataRow row in rows) {
            token.ThrowIfCancellationRequested();
            object? value = ReportScope.Field(row, field);
            if (value is null) continue;
            if (floating) {
                // A power-of-two divisor leaves room for every possible Int32 row count.
                double term = Convert.ToDouble(value, CultureInfo.InvariantCulture) / 2147483648d;
                double next = scaled + term;
                // Keep low-order terms when very large values later cancel.
                correction += Math.Abs(scaled) >= Math.Abs(term) ? (scaled - next) + term : (term - next) + scaled;
                scaled = next;
            } else {
                decimal number = Convert.ToDecimal(value, CultureInfo.InvariantCulture);
                int[] bits = decimal.GetBits(number);
                int scale = (bits[3] >> 16) & 255;
                BigInteger mantissa = ((BigInteger)(uint)bits[2] << 64) | ((BigInteger)(uint)bits[1] << 32) | (uint)bits[0];
                units += (number < 0 ? -mantissa : mantissa) * BigInteger.Pow(10, 28 - scale);
            }
        }
        if (floating) {
            double mean = (scaled + correction) / count * 2147483648d;
            return Math.Max(double.MinValue, Math.Min(double.MaxValue, mean));
        }

        // Round once at the highest precision that fits the decimal mantissa.
        BigInteger divisor = count;
        for (int scale = 28; scale >= 0; scale--, divisor *= 10) {
            BigInteger result = BigInteger.DivRem(BigInteger.Abs(units), divisor, out var remainder);
            if (2 * remainder > divisor || (2 * remainder == divisor && !result.IsEven)) result++;
            if (result >> 96 != 0) continue;
            return new decimal(unchecked((int)(uint)(result & uint.MaxValue)),
                unchecked((int)(uint)((result >> 32) & uint.MaxValue)), unchecked((int)(uint)(result >> 64)), units.Sign < 0, (byte)scale);
        }
        throw Overflow(field);
    }

    private static ReportException Overflow(string field, Exception? inner = null) =>
        new("RDL_SUM_OVERFLOW", field, "An aggregate exceeds the range of its result type.", inner);

    private static ReportException MixedNumericTypes(string field) =>
        new("RDL_SUM_TYPE", field, "Sum requires one consistent numeric representation.");
}
