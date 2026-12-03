using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Evaluates expressions backed by the native literal, field and summary records.</summary>
internal sealed class CrystalStaticExpression : ReportExpression {
    private readonly string? _field;
    private readonly int? _sumIndex;

    internal CrystalStaticExpression(string source, string? field = null, int? sumIndex = null) : base(source) =>
        (_field, _sumIndex) = (field, sumIndex);

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_sumIndex is int index) return scope.RecordSummary(CrystalLayoutReader.DatasetName, index);
        return _field is null ? Source : ReportScope.Field(scope.Rows.SingleOrDefault(), _field);
    }
}
