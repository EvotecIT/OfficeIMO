using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private static string PositionedGroupLabel(ReportRecordGroup group, PositionedBinding binding, string? scope = null) {
        if (group.NamedCurrency is not { } named) return InScope(FieldValue(binding, group.Field));

        var labels = named.Rules.Select(rule => VbString(rule.Label)).Concat([VbString(named.OtherLabel)]);
        string ordinal = InScope(PositionedNamedCurrencyIndex(group, binding));
        string expression = $"CStr(Choose(CInt({ordinal}), {string.Join(", ", labels)}))";
        return RequireNamedGroupExpressionLength(expression, group.Field);

        string InScope(string value) => scope is null ? value : $"First({value}, {VbString(scope)})";
    }

    private static string PositionedNamedCurrencyIndex(ReportRecordGroup group, PositionedBinding binding) {
        var named = group.NamedCurrency!;
        string field = FieldValue(binding, group.Field);
        string amount = $"CDec({field})";
        string fallback = IntegerLiteral(named.Rules.Count + 1);
        string expression = fallback;
        for (int i = named.Rules.Count - 1; i >= 0; i--) {
            var interval = named.Rules[i].Interval;
            var conditions = new List<string>(2);
            if (interval.Lower is decimal lower) {
                conditions.Add($"{amount} {(interval.IncludeLower ? ">=" : ">")} {DecimalLiteral(lower)}");
            }
            if (interval.Upper is decimal upper) {
                conditions.Add($"{amount} {(interval.IncludeUpper ? "<=" : "<")} {DecimalLiteral(upper)}");
            }
            expression = $"If({string.Join(" AndAlso ", conditions)}, {IntegerLiteral(i + 1)}, {expression})";
        }
        expression = $"If(IsNothing({field}), {fallback}, {expression})";
        return RequireNamedGroupExpressionLength(expression, group.Field);
    }

    private static string DecimalLiteral(decimal value) => value.ToString("0.####", CultureInfo.InvariantCulture) + "D";

    private static string IntegerLiteral(int value) => value.ToString(CultureInfo.InvariantCulture);

    private static string RequireNamedGroupExpressionLength(string expression, string field) => expression.Length <= MaxPositionedExpressionLength
        ? expression : throw new ReportException("RDL_EXPORT_LIMIT", field, "The named Currency group exceeds the RDL expression limit.");
}
