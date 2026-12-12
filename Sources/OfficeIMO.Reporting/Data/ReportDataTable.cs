using System.Data;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Data;

/// <summary>Projects existing prepared records without reevaluating any groups or summaries.</summary>
internal readonly record struct ReportDataTable(DataTable Table, ReportEvaluatedRecords? Evaluation) {
    internal const int SchemaVersion = 0;

    internal static string SummaryOperation(ReportRecordSummary definition) => definition.AsPercentageOfReport
        ? "percentageOfReport"
        : definition.Operation switch {
            ReportSummaryOperation.Sum => "sum",
            ReportSummaryOperation.Average => "average",
            ReportSummaryOperation.SampleStandardDeviation => "standardDeviation",
            ReportSummaryOperation.Maximum => "maximum",
            ReportSummaryOperation.Minimum => "minimum",
            ReportSummaryOperation.Count => "count",
            ReportSummaryOperation.DistinctCount => "distinctCount",
            _ => throw new ArgumentOutOfRangeException(nameof(definition))
        };

    internal static IEnumerable<ReportDataTable> From(ReportResult report) {
        foreach (var table in report.Tables) {
            report.EvaluatedRecords.TryGetValue(table.TableName, out var evaluation);
            yield return new ReportDataTable(table, evaluation);
        }
    }

    internal IEnumerable<(ReportGroupResult Group, int StartRow)> Groups() {
        if (Evaluation is null) yield break;
        foreach (var item in Groups(Evaluation.Groups, 0)) yield return item;
    }

    internal static IEnumerable<(ReportGroupResult Group, int StartRow)> Groups(IReadOnlyList<ReportGroupResult> groups, int start) {
        foreach (var group in groups) {
            yield return (group, start);
            start += group.Rows.Count;
        }
    }

    internal IEnumerable<(ReportRecordSummary Definition, object Value)> Summaries(ReportGroupResult? group = null) {
        if (Evaluation is null) yield break;
        var values = group?.Summaries ?? Evaluation.Summaries;
        foreach (var definition in Evaluation.SummaryDefinitions) {
            if (values.TryGetValue(definition.Index, out var value)) yield return (definition, value);
        }
    }
}
