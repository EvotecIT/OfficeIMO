using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private string PositionedRecordAggregate(ReportExpressionDefinition.RecordAggregate summary, PositionedBinding binding,
        PositionedScope scope, string location) {
        string scopeName = summary.InGroup
            ? scope == PositionedScope.Group && binding.GroupName is { } groupName ? groupName
                : throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", location, "The Crystal summary is outside its RDL group scope.")
            : binding.Dataset.Name;
        string function = summary.Operation switch {
            ReportSummaryOperation.Sum => "Sum",
            ReportSummaryOperation.Average => "Avg",
            ReportSummaryOperation.SampleStandardDeviation => "StDev",
            ReportSummaryOperation.Minimum => "Min",
            ReportSummaryOperation.Maximum => "Max",
            ReportSummaryOperation.Count => "Count",
            ReportSummaryOperation.DistinctCount => "CountDistinct",
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", location, "The Crystal summary operation has no qualified RDL translation.")
        };
        bool count = summary.Operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount;
        string input = PositionedAggregateInput(summary, binding, location);
        string arguments = $"{input}, {VbString(scopeName)}";
        string formula = $"{function}({arguments})";
        if (summary.Operation == ReportSummaryOperation.SampleStandardDeviation) {
            // Return a blank for zero or one non-null value, regardless of the renderer's default result.
            formula = $"If(Count({arguments}) < 2, Nothing, CObj({formula}))";
        } else if (summary.Operation == ReportSummaryOperation.Sum) {
            formula = summary.SumIntegerAsNumber
                ? $"If(Count({arguments}) = 0, CObj(0R), CObj({formula}))"
                : $"If(Count({arguments}) = 0, Nothing, CObj({formula}))";
            _positionedCalculatedSumOrder |= binding.Dataset.Execution is { Sorts.Count: > 0 };
        }
        if (formula.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", location, "The Crystal summary exceeds the RDL expression limit.");
        }
        _positionedCalculatesNumbers |= !count;
        _positionedFloatingSummaries |= summary.Operation is ReportSummaryOperation.Sum or ReportSummaryOperation.Average
            or ReportSummaryOperation.SampleStandardDeviation;
        return formula;
    }

    private string PositionedAggregateInput(ReportExpressionDefinition.RecordAggregate summary, PositionedBinding binding, string location) {
        if (summary.IsCalculated && summary.Operation is ReportSummaryOperation.Average or ReportSummaryOperation.Sum) {
            return WritePositionedScalarFormula(summary.Input, binding, PositionedScope.Detail, location, datasetSummand: true);
        }
        Type type = summary.SumIntegerAsNumber || summary.Operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount
            ? typeof(int) : typeof(double);
        if (!summary.IsCalculated && summary.Input is ReportExpressionDefinition.Field field
            && binding.Dataset.FieldTypes?.TryGetValue(field.Name, out Type? actual) == true
            && (actual == type || (summary.Operation == ReportSummaryOperation.Count && (actual == typeof(double) || actual == typeof(string))))) {
            _positionedCalculatesNumbers |= actual == typeof(double);
            string value = FieldValue(binding, field.Name);
            return summary.SumIntegerAsNumber ? $"If(IsNothing({value}), Nothing, CObj(CDbl({value})))" : value;
        }
        throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", location, $"The Crystal summary requires a typed {type.Name} RDL field.");
    }
}
