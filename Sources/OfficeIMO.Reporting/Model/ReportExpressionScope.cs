namespace OfficeIMO.Reporting.Model;

/// <summary>Defines the dataset and enclosing groups visible when binding a source expression.</summary>
internal readonly record struct ReportExpressionScope(IReadOnlyDictionary<string, ReportDataset> Datasets,
    string? Dataset, IReadOnlyList<string> ContainingScopes, bool AllowField, bool AllowAggregate) {
    internal IReadOnlyDictionary<string, ReportParameter>? Parameters { get; init; }
    internal bool AllowPage { get; init; }
}
