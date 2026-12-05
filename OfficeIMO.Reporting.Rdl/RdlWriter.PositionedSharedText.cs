using OfficeIMO.Internal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private const int MaxPositionedScalarNodes = 256;

    private HashSet<ReportExpressionDefinition> FindSharedPositionedText(ReportExpressionDefinition expression) {
        var identity = OfficeReferenceEqualityComparer<ReportExpressionDefinition>.Instance;
        var seen = new HashSet<ReportExpressionDefinition>(identity);
        var repeated = new HashSet<ReportExpressionDefinition>(identity);
        var shared = new HashSet<ReportExpressionDefinition>(identity);
        if (!Visit(expression)) shared.Clear();
        return shared;

        bool Visit(ReportExpressionDefinition node) {
            _token.ThrowIfCancellationRequested();
            if (!seen.Add(node)) {
                if (!repeated.Add(node)) return true;
                if (node is ReportExpressionDefinition.TextSwitch or ReportExpressionDefinition.TextConcatenation or
                    ReportExpressionDefinition.DefaultNumberText) {
                    shared.Add(node);
                    return true;
                }
                // Inlined operations can repeat a shared text value in their descendants.
            }
            if (seen.Count > MaxPositionedScalarNodes) return false;
            foreach (var child in PositionedScalarChildren(node)) {
                if (!Visit(child)) return false;
            }
            return true;
        }
    }

    private static IEnumerable<ReportExpressionDefinition> PositionedScalarChildren(ReportExpressionDefinition node) => node switch {
        ReportExpressionDefinition.TextConcatenation text => text.Terms,
        ReportExpressionDefinition.TextSwitch choice => choice.Cases.SelectMany(item => new[] { item.Test, item.Value }).Append(choice.Fallback),
        ReportExpressionDefinition.DefaultNumberText number => [number.Input],
        ReportExpressionDefinition.ConditionalNumber number => [number.Test, number.WhenTrue, number.WhenFalse],
        ReportExpressionDefinition.NumberArithmetic arithmetic => arithmetic.Terms.Select(term => term.Value),
        ReportExpressionDefinition.Comparison comparison => [comparison.Left, comparison.Right],
        ReportExpressionDefinition.LogicalCondition condition => condition.Terms,
        _ => []
    };
}
