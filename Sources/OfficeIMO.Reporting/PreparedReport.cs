using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>A run prepared with independent application data and an explicit culture.</summary>
internal sealed class PreparedReport {
    private readonly ReportOutputs _outputs;
    private readonly IReadOnlyList<ReportSection> _sections;
    private readonly IReadOnlyList<ReportDataset> _datasets;
    private readonly IReadOnlyDictionary<string, DataTable> _tables;
    private readonly IReadOnlyDictionary<string, object> _parameters;
    private readonly CultureInfo _culture;
    private readonly DateTime? _printDate;
    private readonly ReportFormulaContext _context;
    private readonly TimeZoneInfo _printTimeZone;
    private readonly DateTimeOffset? _dataRefreshedAt;
    private readonly int _maxPages;
    private readonly int _maxWork;
    private readonly RecordEvaluation? _linkedEvaluation;
    private readonly ReportPreparedSubreports? _childBands;
    private readonly IReadOnlyList<ReportAcceptedLoss> _acceptedLosses;

    internal PreparedReport(ReportOutputs outputs, IReadOnlyList<ReportSection> sections,
        IReadOnlyList<ReportDataset> datasets,
        IReadOnlyDictionary<string, DataTable> tables, IReadOnlyDictionary<string, object> parameters,
        CultureInfo culture, DateTime? printDate, DateTimeOffset? dataRefreshedAt, ReportData options,
        ReportPositionedSubreports? subreports, (long Rows, long Cells) footprint, IReadOnlyList<ReportAcceptedLoss> acceptedLosses,
        CancellationToken token) {
        _outputs = outputs;
        _sections = sections;
        _datasets = datasets;
        _tables = tables;
        _parameters = parameters;
        _culture = culture;
        _printDate = printDate;
        _printTimeZone = options.TimeZone;
        _context = new ReportFormulaContext(options);
        _dataRefreshedAt = dataRefreshedAt;
        _maxPages = options.MaxPages;
        _maxWork = options.MaxWork;
        _acceptedLosses = acceptedLosses;
        if (subreports is null) return;

        var evaluated = Evaluate(token);
        try {
            var scope = CreateScope(evaluated);
            if (_sections.Count == 1) scope = scope.ForSection(_sections[0]);
            _childBands = subreports.Prepare(options, scope, footprint, token);
            _linkedEvaluation = evaluated with { RemainingWork = scope.RemainingWork, Samples = scope.Samples };
        } catch {
            evaluated.Dispose();
            throw;
        }
    }

    /// <summary>Evaluates the report and materializes the requested output data without calling a database.</summary>
    internal ReportResult Run(CancellationToken cancellationToken = default) => Run(_outputs, cancellationToken);

    /// <summary>Evaluates a subset of the prepared outputs.</summary>
    internal ReportResult Run(ReportOutputs outputs, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var evaluated = _linkedEvaluation ?? Evaluate(cancellationToken);
        try {
            IReadOnlyList<ReportPage> pages = Array.Empty<ReportPage>();
            var flow = (outputs & ReportDocument.FlowOutputs) != 0 ? new List<ReportFlowSection>() : null;
            bool paginate = (outputs & ReportDocument.PaginatedOutputs) != 0;
            if (paginate || flow is not null) {
                var scope = CreateScope(evaluated, captureFlow: flow is not null, omitPageFields: !paginate);
                if (paginate) {
                    pages = ReportPaginator.Paginate(_sections, scope, _maxPages, cancellationToken, flow);
                } else {
                    foreach (var section in _sections) flow!.Add(ReportFlowSection.Measure(section, scope.ForSection(section), cancellationToken));
                }
            }
            return new ReportResult(outputs, pages, evaluated.Tables, evaluated.Records) {
                Culture = _culture,
                WorkLimit = _maxWork,
                Diagnostics = Array.AsReadOnly(_acceptedLosses.Select(loss => loss.Diagnostic).ToArray()),
                AcceptedLosses = _acceptedLosses,
                FlowSections = flow?.ToArray() ?? Array.Empty<ReportFlowSection>()
            };
        } catch {
            if (_linkedEvaluation is null) evaluated.Dispose();
            throw;
        }
    }

    private ReportScope CreateScope(RecordEvaluation evaluation, bool captureFlow = false, bool omitPageFields = false) =>
        ReportScope.Root(evaluation.Tables, _culture, evaluation.RemainingWork, evaluation.Records, _printDate, _parameters,
            captureFlow, omitPageFields, _dataRefreshedAt, _childBands, _printTimeZone, evaluation.Samples, _context);

    private RecordEvaluation Evaluate(CancellationToken token) {
        var evaluated = new Dictionary<string, ReportEvaluatedRecords>(StringComparer.Ordinal);
        try {
            ReportScope? scope = null;
            foreach (var dataset in _datasets) {
                if (dataset.Execution is null) continue;
                token.ThrowIfCancellationRequested();
                scope ??= ReportScope.Root(_tables, _culture, _maxWork, printDate: _printDate, parameters: _parameters,
                    dataRefreshedAt: _dataRefreshedAt, printTimeZone: _printTimeZone, context: _context);
                bool includeGroupMetadata = (_outputs & (ReportOutputs.Json | ReportOutputs.Xml)) != 0;
                evaluated.Add(dataset.Name, dataset.Execution.Evaluate(_tables[dataset.Name], scope, token, includeGroupMetadata));
            }
            var tables = evaluated.Count == 0 ? _tables : _tables.ToDictionary(pair => pair.Key,
                pair => evaluated.TryGetValue(pair.Key, out var result) ? result.Table : pair.Value, StringComparer.Ordinal);
            return new RecordEvaluation(tables, evaluated, scope?.RemainingWork ?? _maxWork, scope?.Samples ?? default);
        } catch {
            foreach (var result in evaluated.Values) result.Table.Dispose();
            throw;
        }
    }

    private sealed record RecordEvaluation(IReadOnlyDictionary<string, DataTable> Tables,
        IReadOnlyDictionary<string, ReportEvaluatedRecords> Records, int RemainingWork, ReportScope.SamplePosition Samples) : IDisposable {
        public void Dispose() {
            foreach (var result in Records.Values) result.Table.Dispose();
        }
    }
}
