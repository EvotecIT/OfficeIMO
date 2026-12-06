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
            ReportSummaryOperation.Average => "Avg",
            ReportSummaryOperation.SampleStandardDeviation => "StDev",
            ReportSummaryOperation.Minimum => "Min",
            ReportSummaryOperation.Maximum => "Max",
            ReportSummaryOperation.Count => "Count",
            ReportSummaryOperation.DistinctCount => "CountDistinct",
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", location, "The Crystal summary operation has no qualified RDL translation.")
        };
        bool count = summary.Operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount;
        string input;
        if (summary.IsCalculated && summary.Operation == ReportSummaryOperation.Average) {
            input = WritePositionedScalarFormula(summary.Input, binding, PositionedScope.Detail, location, datasetSummand: true);
        } else if (!summary.IsCalculated && summary.Input is ReportExpressionDefinition.Field field) {
            Type required = count ? typeof(int) : typeof(double);
            if (binding.Dataset.FieldTypes?.TryGetValue(field.Name, out Type? actual) != true || actual != required) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", location,
                    $"The Crystal {function} summary requires a typed {required.Name} RDL field.");
            }
            input = FieldValue(binding, field.Name);
        } else {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SUM", location, "This Crystal summary requires a direct RDL field.");
        }

        string arguments = $"{input}, {VbString(scopeName)}";
        string formula = $"{function}({arguments})";
        if (summary.Operation == ReportSummaryOperation.SampleStandardDeviation) {
            // Return a blank for zero or one non-null value, regardless of the renderer's default result.
            formula = $"If(Count({arguments}) < 2, Nothing, CObj({formula}))";
        }
        if (formula.Length > MaxPositionedExpressionLength) {
            throw new ReportException("RDL_EXPORT_LIMIT", location, "The Crystal summary exceeds the RDL expression limit.");
        }
        _positionedCalculatesNumbers |= !count;
        _positionedFloatingSummaries |= summary.Operation is ReportSummaryOperation.Average or ReportSummaryOperation.SampleStandardDeviation;
        return formula;
    }
}
