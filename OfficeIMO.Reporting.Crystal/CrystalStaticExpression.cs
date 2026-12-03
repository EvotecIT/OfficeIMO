using System.Data;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Evaluates expressions backed by the native literal, field and summary records.</summary>
internal sealed class CrystalStaticExpression : ReportExpression {
    private readonly string? _field;
    private readonly CrystalSavedFieldType? _sumType;

    internal CrystalStaticExpression(string source, string? field = null, CrystalSavedFieldType? sumType = null) : base(source) =>
        (_field, _sumType) = (field, sumType);

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_field is null) return Source;
        if (_sumType is null) return ReportScope.Field(scope.Rows.SingleOrDefault(), _field);

        var records = scope.AggregateRows(CrystalLayoutReader.DatasetName);
        return scope.CachedAggregate(this, records, () => {
            scope.SpendWork(records.Count);
            if (_sumType == CrystalSavedFieldType.Number) return SumNumbers(records, _field, cancellationToken);
            decimal sum = 0;
            try {
                foreach (var record in records) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (ReportScope.Field(record, _field) is { } value) {
                        sum += value is int integer ? integer : (decimal)value;
                    }
                }
            } catch (OverflowException exception) {
                throw new ReportException("CRYSTAL_SUM_RANGE", Source, "The Crystal summary exceeds the supported decimal range.", exception);
            }
            return sum;
        });
    }

    private double SumNumbers(IReadOnlyList<DataRow> records, string field, CancellationToken token) {
        double sum = 0;
        foreach (var record in records) {
            token.ThrowIfCancellationRequested();
            if (ReportScope.Field(record, field) is double value) sum += value;
        }
        if (double.IsInfinity(sum) || double.IsNaN(sum)) {
            throw new ReportException("CRYSTAL_SUM_RANGE", Source, "The Crystal summary requires a finite total.");
        }
        return sum;
    }
}
