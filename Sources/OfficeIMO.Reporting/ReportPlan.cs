using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>An immutable operation-specific report plan.</summary>
internal sealed class ReportPlan {
    private readonly IReadOnlyList<ReportDataset> _datasets;
    private readonly IReadOnlyList<ReportSection> _sections;
    private readonly CultureInfo _defaultCulture;
    private readonly IReadOnlyList<ReportParameter> _parameters;
    private readonly ReportPositionedSubreports? _positionedSubreports;
    private readonly IReadOnlyList<ReportAcceptedLoss> _acceptedLosses;
    private readonly OfficeLossPolicy _lossPolicy;

    internal ReportPlan(ReportOutputs outputs, IReadOnlyList<ReportDataset> datasets,
        IReadOnlyList<ReportSection> sections, CultureInfo defaultCulture, IReadOnlyList<ReportParameter> parameters,
        ReportPositionedSubreports? positionedSubreports, IReadOnlyList<ReportAcceptedLoss> acceptedLosses, OfficeLossPolicy lossPolicy) {
        Outputs = outputs;
        _datasets = datasets;
        _sections = sections;
        _defaultCulture = defaultCulture;
        _parameters = parameters;
        _positionedSubreports = positionedSubreports;
        _acceptedLosses = acceptedLosses;
        _lossPolicy = lossPolicy;
        Diagnostics = Array.AsReadOnly(acceptedLosses.Select(loss => loss.Diagnostic).ToArray());
    }

    internal ReportOutputs Outputs { get; }

    internal IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }

    /// <summary>Validates and snapshots application-provided tables for an independent run.</summary>
    internal PreparedReport Prepare(ReportData options, CultureInfo? outputCulture = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(options);
        CultureInfo culture = outputCulture ?? options.Culture ?? _defaultCulture;
        var timeZone = options.TimeZone ?? throw new ArgumentNullException(nameof(options.TimeZone));
        DateTime? printDate = options.PrintDate is { } instant ? TimeZoneInfo.ConvertTime(instant, timeZone).DateTime : null;
        var dataRefreshedAt = options.RefreshedAt;
        if ((Outputs & ReportDocument.PresentationOutputs) != 0) {
            if (printDate is null && _sections.Any(section => section.PageBands?.RequiresPrintDate == true)) {
                throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(options.PrintDate), "The report shows its print date. Set ReportData.PrintDate.");
            }
            if (dataRefreshedAt is null && _sections.Any(section => section.PageBands?.RequiresDataRefresh == true)) {
                throw new ReportException("REPORT_DATA_REFRESH_MISSING", nameof(options.RefreshedAt),
                    "The report shows when its data was retrieved. Set ReportData.RefreshedAt.");
            }
        }
        var parameters = options.Parameters.Snapshot(_parameters, cancellationToken, options.MaxWork);
        var (tables, rowCount, cellCount) = options.Resolve(_datasets, requireAll: true);

        var snapshots = new Dictionary<string, DataTable>(StringComparer.Ordinal);
        try {
            foreach (var dataset in _datasets) {
                snapshots.Add(dataset.Name, dataset.Snapshot(tables[dataset.Name], cancellationToken));
            }
            return new PreparedReport(Outputs, _sections, _datasets, snapshots, parameters,
                CultureInfo.ReadOnly((CultureInfo)culture.Clone()), printDate, dataRefreshedAt, options,
                _positionedSubreports, (rowCount, cellCount), _acceptedLosses, _lossPolicy, cancellationToken);
        } catch {
            foreach (var snapshot in snapshots.Values) snapshot.Dispose();
            throw;
        }
    }
}
