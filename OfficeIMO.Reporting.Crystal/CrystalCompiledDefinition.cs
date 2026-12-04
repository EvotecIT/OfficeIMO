using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalCompiledDefinition(ReportDataset Dataset, IReadOnlyList<ReportParameter> Parameters,
    IReadOnlyList<CrystalParameterBinding> ParameterBindings, IReadOnlyDictionary<int, CrystalComputedField> ComputedFields,
    bool RecordSelectionUsesParameters,
    IReadOnlyDictionary<int, CrystalPrintCondition> PrintConditions, IReadOnlyList<ReportRecordSum> Summaries,
    IReadOnlyList<ReportRunningSum> RunningSums, IReadOnlyList<CrystalCrossTabBinding> CrossTabs) {
    internal bool CommandUsesParameters => ParameterBindings.Any(binding => binding.IsCommand);
}

internal readonly record struct CrystalParameterBinding(int Identifier, bool IsCommand);
