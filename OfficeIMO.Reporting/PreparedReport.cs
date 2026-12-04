using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>A run prepared with independent application data and an explicit culture.</summary>
public sealed class PreparedReport {
    private readonly ReportOutputs _outputs;
    private readonly IReadOnlyList<ReportSection> _sections;
    private readonly IReadOnlyList<ReportDataset> _datasets;
    private readonly IReadOnlyDictionary<string, DataTable> _tables;
    private readonly IReadOnlyDictionary<string, object> _parameters;
    private readonly CultureInfo _culture;
    private readonly DateTime? _printDate;
    private readonly DateTimeOffset? _dataRefreshedAt;
    private readonly int _maxPages;
    private readonly int _maxWork;

    internal PreparedReport(ReportOutputs outputs, IReadOnlyList<ReportSection> sections,
        IReadOnlyList<ReportDataset> datasets,
        IReadOnlyDictionary<string, DataTable> tables, IReadOnlyDictionary<string, object> parameters,
        CultureInfo culture, DateTime? printDate, DateTimeOffset? dataRefreshedAt, int maxPages, int maxWork) {
        _outputs = outputs;
        _sections = sections;
        _datasets = datasets;
        _tables = tables;
        _parameters = parameters;
        _culture = culture;
        _printDate = printDate;
        _dataRefreshedAt = dataRefreshedAt;
        _maxPages = maxPages;
        _maxWork = maxWork;
    }

    /// <summary>Evaluates the report and materializes the requested output data without calling a database.</summary>
    public ReportResult Run(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var evaluated = new Dictionary<string, ReportEvaluatedRecords>(StringComparer.Ordinal);
        try {
            ReportScope? inputScope = null;
            foreach (var dataset in _datasets) {
                if (dataset.Execution is null) continue;
                cancellationToken.ThrowIfCancellationRequested();
                inputScope ??= ReportScope.Root(_tables, _culture, _maxWork, printDate: _printDate, parameters: _parameters,
                    dataRefreshedAt: _dataRefreshedAt);
                evaluated.Add(dataset.Name, dataset.Execution.Evaluate(_tables[dataset.Name], inputScope, cancellationToken));
            }
            var tables = evaluated.Count == 0 ? _tables : _tables.ToDictionary(pair => pair.Key,
                pair => evaluated.TryGetValue(pair.Key, out var result) ? result.Table : pair.Value, StringComparer.Ordinal);
            IReadOnlyList<ReportPage> pages = Array.Empty<ReportPage>();
            var flow = (_outputs & ReportDefinition.FlowOutputs) != 0 ? new List<ReportFlowSection>() : null;
            bool paginate = (_outputs & ReportDefinition.PaginatedOutputs) != 0;
            if (paginate || flow is not null) {
                var scope = ReportScope.Root(tables, _culture, inputScope?.RemainingWork ?? _maxWork, evaluated, _printDate, _parameters,
                    captureFlow: flow is not null, omitPageFields: !paginate, dataRefreshedAt: _dataRefreshedAt);
                if (paginate) {
                    pages = ReportPaginator.Paginate(_sections, scope, _maxPages, cancellationToken, flow);
                } else {
                    foreach (var section in _sections) flow!.Add(ReportFlowSection.Measure(section, scope, cancellationToken));
                }
            }
            return new ReportResult(_outputs, pages, tables, evaluated) {
                Culture = _culture,
                WorkLimit = _maxWork,
                FlowSections = flow?.ToArray() ?? Array.Empty<ReportFlowSection>()
            };
        } catch {
            foreach (var result in evaluated.Values) result.Table.Dispose();
            throw;
        }
    }
}
