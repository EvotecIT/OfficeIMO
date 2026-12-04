using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalCompiledDefinition(ReportDataset Dataset, IReadOnlyList<ReportParameter> Parameters,
    IReadOnlyDictionary<int, CrystalComputedField> ComputedFields, bool RecordSelectionUsesParameters, bool CommandUsesParameters,
    IReadOnlyDictionary<int, CrystalPrintCondition> PrintConditions, IReadOnlyList<ReportRecordSum> Summaries,
    IReadOnlyList<ReportRunningSum> RunningSums, IReadOnlyList<CrystalCrossTabBinding> CrossTabs);
