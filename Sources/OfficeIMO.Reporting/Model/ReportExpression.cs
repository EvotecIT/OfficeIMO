namespace OfficeIMO.Reporting.Model;

/// <summary>A source-preserving expression that is evaluated by its format owner.</summary>
internal abstract class ReportExpression {
    protected ReportExpression(string source) => Source = source;

    internal string Source { get; }
    internal virtual bool ForceLiteralSource => false;
    internal virtual bool DependsOnPage => false;
    internal virtual bool DependsOnPageCount => DependsOnPage;
    internal virtual bool DependsOnCurrentField => false;
    internal virtual ReportExpressionDefinition? Definition => null;

    internal abstract object? Evaluate(ReportScope scope, CancellationToken cancellationToken);
}
