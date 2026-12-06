using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private CrystalDeclarativeFormula BindScopedSummaryFormula(DeclarativeSource source) {
        var bound = new Dictionary<(ReportSummaryOperation Operation, string Field, bool InGroup), ReportRecordSummary>();
        foreach (var reference in source.References) {
            var summary = _sums.Find(item => item.Index == reference.Index);
            Require(summary is { AsPercentageOfReport: false, Operation: ReportSummaryOperation.Sum or ReportSummaryOperation.Count },
                "Unresolved scoped formula summary");
            var field = _fields.FirstOrDefault(item => item.Name == summary!.Field);
            bool count = summary!.Operation == ReportSummaryOperation.Count;
            Require(reference.Name == (count ? "Count of " : "Sum of ") + summary.Field &&
                (count || field?.Type == CrystalSavedFieldType.Number || summary.SumIntegerAsNumber),
                "Conflicting scoped formula summary operand");
            var key = SummaryKey(summary.Operation, summary.Field, summary.InGroup);
            Require(!bound.ContainsKey(key), "Ambiguous scoped formula summary");
            bound.Add(key, summary);
        }
        var used = new HashSet<int>();
        var expression = CrystalDeclarativeFormula.Compile(source.Name, source.Source, source.Type,
            (_, _) => throw Unsupported("Scoped formula operands must name declared summaries"), resolveSummary: Resolve);
        Require(used.Count == bound.Count && (expression.UsesGroupSummary || expression.UsesReportSummary),
            "Unused scoped formula summary");
        return expression;

        CrystalDeclarativeFormula.Operand Resolve(ReportSummaryOperation operation, string field, string? group) {
            bool inGroup = group is not null;
            Require(!inGroup || StringComparer.OrdinalIgnoreCase.Equals(group, _group?.Field), "Scoped formula group field");
            Require(bound.TryGetValue(SummaryKey(operation, field, inGroup), out var summary), "Undeclared scoped formula summary");
            used.Add(summary!.Index);
            ReportExpressionDefinition definition = operation == ReportSummaryOperation.Sum && !summary.SumIntegerAsNumber
                ? new ReportExpressionDefinition.Sum(summary.Field, inGroup)
                : new ReportExpressionDefinition.RecordAggregate(operation, new ReportExpressionDefinition.Field(summary.Field),
                    inGroup, IsCalculated: false, SumIntegerAsNumber: summary.SumIntegerAsNumber);
            return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false, Evaluate,
                PrintUsage: inGroup ? CrystalDeclarativeFormula.PrintFields.GroupSummary : CrystalDeclarativeFormula.PrintFields.ReportSummary,
                IsInteger: operation == ReportSummaryOperation.Count, Definition: definition);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                var value = inGroup ? scope.GroupSummary(summary.Index) : scope.RecordSummary(CrystalLayoutReader.DatasetName, summary.Index);
                return value is int count ? (double)count : value;
            }
        }
    }

    private static (ReportSummaryOperation Operation, string Field, bool InGroup) SummaryKey(
        ReportSummaryOperation operation, string field, bool inGroup) => (operation, field.ToUpperInvariant(), inGroup);
}
