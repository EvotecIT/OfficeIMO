using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Evaluates expressions backed by the native literal, field and summary records.</summary>
internal sealed class CrystalStaticExpression : ReportExpression {
    private readonly string? _field;
    private readonly int? _sumIndex;
    private readonly Func<ReportScope, object?>? _value;

    internal CrystalStaticExpression(string source, string? field = null, int? sumIndex = null) : base(source) =>
        (_field, _sumIndex) = (field, sumIndex);

    internal CrystalStaticExpression(string source, Func<ReportScope, object?> value, bool dependsOnPage = false) : base(source) {
        _value = value;
        DependsOnPage = dependsOnPage;
    }

    internal override bool DependsOnPage { get; }

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_value is not null) return _value(scope);
        if (_sumIndex is int index) return scope.RecordSummary(CrystalLayoutReader.DatasetName, index);
        return _field is null ? Source : ReportScope.Field(scope.Rows.SingleOrDefault(), _field);
    }
}
