using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Evaluates expressions backed by the native literal, field and summary records.</summary>
internal sealed class CrystalStaticExpression : ReportExpression {
    private readonly string? _field;
    private readonly int? _sumIndex;
    private readonly Func<ReportScope, object?>? _value;

    internal CrystalStaticExpression(string source, string? field = null, int? sumIndex = null) : base(source) {
        (_field, _sumIndex) = (field, sumIndex);
        Definition = field is null ? new ReportExpressionDefinition.Literal(source) :
            sumIndex is null ? new ReportExpressionDefinition.Field(field) :
            new ReportExpressionDefinition.Sum(field, InGroup: false);
    }

    internal CrystalStaticExpression(string source, Func<ReportScope, object?> value, bool dependsOnPage = false,
        ReportExpressionDefinition? definition = null) : base(source) {
        _value = value;
        DependsOnPage = dependsOnPage;
        Definition = definition;
    }

    internal override bool DependsOnPage { get; }
    internal override bool DependsOnPageCount =>
        DependsOnPage && Definition is not ReportExpressionDefinition.PageNumber { IncludeTotal: false };
    internal override ReportExpressionDefinition? Definition { get; }

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_value is not null) return _value(scope);
        if (_sumIndex is int index) return scope.RecordSummary(CrystalLayoutReader.DatasetName, index);
        return _field is null ? Source : scope.CurrentRecordField(_field);
    }
}
