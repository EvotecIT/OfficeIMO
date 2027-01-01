using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalCompiledDefinition(ReportDataset Dataset, IReadOnlyList<ReportParameter> Parameters,
    IReadOnlyList<CrystalParameterBinding> ParameterBindings, IReadOnlyDictionary<int, CrystalComputedField> ComputedFields,
    bool RecordSelectionUsesParameters,
    IReadOnlyDictionary<int, CrystalPrintCondition> PrintConditions, IReadOnlyList<ReportRecordSummary> Summaries,
    IReadOnlyList<CrystalRunningSum> RunningSums, IReadOnlyList<CrystalCrossTabBinding> CrossTabs,
    IReadOnlyDictionary<int, ReportChartGrid> ChartGrids) {
    internal IReadOnlyDictionary<int, CrystalStaticExpression> SqlDayDifferences { get; init; }
        = new Dictionary<int, CrystalStaticExpression>();
    internal CrystalSharedNumberExpression? SharedNumber { get; init; }
    internal bool HasProcedureGroups { get; init; }
    internal bool SelectionRequiresRefresh { get; init; }
    internal bool CommandUsesParameters => ParameterBindings.Any(binding => binding.IsCommand);
    internal int VariableCount { get; init; }
    internal bool HasTabularOnlyOptions { get; init; }
    internal bool IsVersionTen { get; init; }
    internal bool IsVersionEleven { get; init; }
    internal bool IsVersionTwelve { get; init; }
    internal bool IsVersionFourteen { get; init; }
}

internal readonly record struct CrystalParameterBinding(int Identifier, bool IsCommand);

internal sealed record CrystalRunningSum(CrystalSavedFieldType Type, ReportExpression Expression, int Depth);
