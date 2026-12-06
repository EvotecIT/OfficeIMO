using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Limits the observed bare integer style to the value range checked against native output.</summary>
internal sealed class CrystalNonNegativeIntegerExpression(ReportExpression value) : ReportExpression(value.Source) {
    internal override bool DependsOnPage => value.DependsOnPage;
    internal override ReportExpressionDefinition? Definition => value.Definition switch {
        ReportExpressionDefinition.Field integerField => new ReportExpressionDefinition.NonNegativeIntegerField(integerField.Name),
        ReportExpressionDefinition.RecordAggregate { Operation: ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount }
            count => count,
        _ => null
    };

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        var result = value.Evaluate(scope, cancellationToken);
        if (result is int number && number < 0) {
            throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", Source,
                "The negative integer layout is outside the qualified print profile.");
        }
        return result;
    }
}
