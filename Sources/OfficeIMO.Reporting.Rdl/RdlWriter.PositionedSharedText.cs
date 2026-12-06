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
                if (node is ReportExpressionDefinition.TextSwitch or ReportExpressionDefinition.TextConcatenation or ReportExpressionDefinition.ConditionalText or
                    ReportExpressionDefinition.DefaultNumberText or ReportExpressionDefinition.IntegerNumberText
                    or ReportExpressionDefinition.SelectCase { ResultKind: ReportComparisonKind.OrdinalText }) {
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
        ReportExpressionDefinition.ConditionalText text => [text.Test, text.WhenTrue, text.WhenFalse],
        ReportExpressionDefinition.ConditionalColor color => [color.Condition],
        ReportExpressionDefinition.TextSwitch choice when LiteralLookupSelector(choice.Cases, choice.Fallback, numeric: false) is { } lookup => [lookup.Left],
        ReportExpressionDefinition.TextSwitch choice => choice.Cases.SelectMany(item => new[] { item.Test, item.Value }).Append(choice.Fallback),
        ReportExpressionDefinition.NumberSwitch choice when LiteralLookupSelector(choice.Cases, choice.Fallback, numeric: true) is { } lookup => [lookup.Left],
        ReportExpressionDefinition.NumberSwitch choice => choice.Cases.SelectMany(item => new[] { item.Test, item.Value }).Append(choice.Fallback),
        ReportExpressionDefinition.SelectCase choice => choice.Cases.SelectMany(arm => arm.Matches.SelectMany(SelectOperands).Append(arm.Value))
            .Prepend(choice.Selector).Append(choice.Fallback),
        ReportExpressionDefinition.DefaultNumberText number => [number.Input],
        ReportExpressionDefinition.IntegerNumberText number => [number.Input],
        ReportExpressionDefinition.ConditionalNumber number => [number.Test, number.WhenTrue, number.WhenFalse],
        ReportExpressionDefinition.ConditionalBoolean boolean => [boolean.Test, boolean.WhenTrue, boolean.WhenFalse],
        ReportExpressionDefinition.NumberArithmetic arithmetic => arithmetic.Terms.Select(term => term.Value),
        ReportExpressionDefinition.NumberProduct product => product.Factors.Select(factor => factor.Value),
        ReportExpressionDefinition.NumberFunction number => [number.Input],
        ReportExpressionDefinition.DateDayDifference difference => [difference.Left, difference.Right],
        ReportExpressionDefinition.Comparison comparison => [comparison.Left, comparison.Right],
        ReportExpressionDefinition.LogicalCondition condition => condition.Terms,
        ReportExpressionDefinition.LogicalNegation negation => [negation.Operand],
        _ => []
    };

    private static IEnumerable<ReportExpressionDefinition> SelectOperands(ReportExpressionDefinition.SelectMatch match) {
        yield return match.Value;
        if (match.UpperBound is { } upper) yield return upper;
    }

    private static ReportExpressionDefinition.Comparison? LiteralLookupSelector(
        IReadOnlyList<(ReportExpressionDefinition Test, ReportExpressionDefinition Value)> cases, ReportExpressionDefinition fallback,
        bool numeric) {
        if (cases.Count is < 2 or > MaxPositionedScalarNodes || !MatchesResult(fallback) ||
            cases[0].Test is not ReportExpressionDefinition.Comparison {
                Kind: ReportComparisonKind.OrdinalText or ReportComparisonKind.Number, Operator: ReportComparisonOperator.Equal } first) {
            return null;
        }
        return cases.All(item => MatchesResult(item.Value) &&
            item.Test is ReportExpressionDefinition.Comparison { Operator: ReportComparisonOperator.Equal } test &&
            test.Kind == first.Kind && SameSelector(test.Left, first.Left) &&
            (first.Kind == ReportComparisonKind.OrdinalText ? test.Right is ReportExpressionDefinition.Literal
                : test.Right is ReportExpressionDefinition.IntegerLiteral or ReportExpressionDefinition.NumberLiteral)) ? first : null;

        bool MatchesResult(ReportExpressionDefinition value) => numeric
            ? value is ReportExpressionDefinition.IntegerLiteral or ReportExpressionDefinition.NumberLiteral
            : value is ReportExpressionDefinition.Literal;
    }
}
