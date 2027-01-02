using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Serialization;
using Expr = OfficeIMO.Reporting.Model.ReportExpressionDefinition;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Binds native and exchanged subreport expressions to the same parent row.</summary>
internal static class CrystalLinkedRowExpression {
    internal static ReportExpression ReadExchange(string name, string source, ReportDataset dataset, ReportBandKind band, bool suppress) {
        try {
            return Parse(name, source, field => dataset.FieldTypes is { } types && types.TryGetValue(field, out var type)
                && (type == typeof(int) || (suppress && type == typeof(double))), band, suppress);
        } catch (ReportException exception) when (exception.Code == "CRYSTAL_DATA_UNSUPPORTED") {
            throw ReportSerializationJson.Invalid(exception.Location, exception.Message);
        }
    }

    internal static ReportExpression Parse(string name, string source, Func<string, bool> acceptsField, ReportBandKind band, bool suppress) {
        var type = suppress ? CrystalSavedFieldType.Boolean : CrystalSavedFieldType.String;
        var expression = CrystalDeclarativeFormula.Compile(name, source, type, Bind);
        bool visible = suppress && band == ReportBandKind.Detail && expression.Definition is Expr.Comparison(
            Expr.BooleanLiteral(false), Expr.BooleanLiteral(true), ReportComparisonOperator.Equal, ReportComparisonKind.Boolean);
        if (expression.RequiresPrintPass || (!expression.RequiresDetailRows && !visible))
            throw Invalid("The expression must depend only on the current parent record.");

        // Preserve the link directory's unambiguous integer lookup contract.
        if (expression.Definition is Expr.TextSwitch choices) {
            var keys = new HashSet<(string Field, int Value)>();
            foreach (var item in choices.Cases) {
                if (item.Test is Expr.Comparison(Expr.RequiredNumberField(var field, true), Expr.IntegerLiteral(var value),
                    ReportComparisonOperator.Equal, ReportComparisonKind.Number) && !keys.Add((field, value)))
                    throw Invalid("A linked switch case is repeated.");
            }
        }
        return expression;

        CrystalDeclarativeFormula.Operand Bind(string field, CrystalDeclarativeFormula.ReferenceKind kind) {
            if (kind != CrystalDeclarativeFormula.ReferenceKind.Field || !acceptsField(field))
                throw Invalid("The formula references an unbound numeric field.");
            return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, true, Read, IsInteger: !suppress,
                Definition: new Expr.RequiredNumberField(field, IntegerOnly: !suppress), IsDatabaseField: true);

            object Read(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                return scope.CurrentRecordField(field) switch {
                    int value => (double)value,
                    double value when suppress && !double.IsNaN(value) && !double.IsInfinity(value) => value,
                    _ => throw new ReportException("CRYSTAL_SUBREPORT_LINK_VALUE", name, suppress
                        ? "The linked suppression requires a finite numeric value."
                        : "The linked detail expression requires a non-null integer.")
                };
            }
        }

        ReportException Invalid(string message) => new("CRYSTAL_DATA_UNSUPPORTED", name, message);
    }
}
