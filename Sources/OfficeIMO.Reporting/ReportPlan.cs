using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>An immutable operation-specific report plan.</summary>
public sealed class ReportPlan {
    private readonly IReadOnlyList<ReportDataset> _datasets;
    private readonly IReadOnlyList<ReportSection> _sections;
    private readonly CultureInfo _defaultCulture;
    private readonly IReadOnlyList<ReportParameter> _parameters;
    private readonly ReportPositionedSubreports? _positionedSubreports;
    private readonly IReadOnlyList<ReportAcceptedLoss> _acceptedLosses;

    internal ReportPlan(ReportOutputs outputs, IReadOnlyList<ReportDataset> datasets,
        IReadOnlyList<ReportSection> sections, CultureInfo defaultCulture, IReadOnlyList<ReportParameter> parameters,
        ReportPositionedSubreports? positionedSubreports, IReadOnlyList<ReportAcceptedLoss> acceptedLosses) {
        Outputs = outputs;
        _datasets = datasets;
        _sections = sections;
        _defaultCulture = defaultCulture;
        _parameters = parameters;
        _positionedSubreports = positionedSubreports;
        _acceptedLosses = acceptedLosses;
        Diagnostics = Array.AsReadOnly(acceptedLosses.Select(loss => loss.Diagnostic).ToArray());
    }

    /// <summary>Gets the outputs covered by this plan.</summary>
    public ReportOutputs Outputs { get; }

    /// <summary>Gets the presentation differences accepted when compiling this plan.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }

    /// <summary>Validates and snapshots application-provided tables for an independent run.</summary>
    public PreparedReport Prepare(ReportRunOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(options);
        CultureInfo culture = options.Culture ?? _defaultCulture;
        var timeZone = options.TimeZone ?? throw new ArgumentNullException(nameof(options.TimeZone));
        DateTime? printDate = options.PrintDate is { } instant ? TimeZoneInfo.ConvertTime(instant, timeZone).DateTime : null;
        var dataRefreshedAt = options.DataRefreshedAt;
        if ((Outputs & ReportDefinition.PresentationOutputs) != 0) {
            if (printDate is null && _sections.Any(section => section.PageBands?.RequiresPrintDate == true)) {
                throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(options.PrintDate), "Supply the print date in the report run options.");
            }
            if (dataRefreshedAt is null && _sections.Any(section => section.PageBands?.RequiresDataRefresh == true)) {
                throw new ReportException("REPORT_DATA_REFRESH_MISSING", nameof(options.DataRefreshedAt),
                    "Supply the data retrieval time and local offset in the report run options.");
            }
        }
        if (options.MaxRows <= 0 || options.MaxPages <= 0 || options.MaxDataCells <= 0 || options.MaxWork <= 0) {
            throw new ArgumentOutOfRangeException(nameof(options), "Report limits must be positive.");
        }
        var parameters = options.Parameters.Snapshot(_parameters, cancellationToken, options.MaxWork);

        long rowCount = 0;
        long cellCount = 0;
        foreach (var dataset in _datasets) {
            cancellationToken.ThrowIfCancellationRequested();
            if (dataset.SavedRows is not null && options.Data.ContainsKey(dataset.Name)) {
                throw new ReportException("REPORT_SAVED_DATA_CONFLICT", dataset.Name,
                    "Load the definition for application data before supplying replacement rows.");
            }
            if (dataset.SavedRows is null && !options.Data.ContainsKey(dataset.Name)) {
                throw new ReportException("REPORT_BINDING_MISSING", dataset.Name,
                    $"Supply a table for dataset '{dataset.Name}'.");
            }

            var table = dataset.SavedRows ?? options.Data[dataset.Name];
            cellCount += (long)table.Rows.Count * dataset.Fields.Count;
            if (cellCount > options.MaxDataCells) {
                throw new ReportException("REPORT_CELL_LIMIT", dataset.Name,
                    $"The report accepts up to {options.MaxDataCells} supplied cells.");
            }
            rowCount += table.Rows.Count;
            if (rowCount > options.MaxRows) {
                throw new ReportException("REPORT_ROW_LIMIT", dataset.Name,
                    $"The report accepts up to {options.MaxRows} supplied rows.");
            }
        }

        var snapshots = new Dictionary<string, DataTable>(StringComparer.Ordinal);
        try {
            foreach (var dataset in _datasets) {
                snapshots.Add(dataset.Name, dataset.Snapshot(dataset.SavedRows ?? options.Data[dataset.Name], cancellationToken));
            }
            return new PreparedReport(Outputs, _sections, _datasets, snapshots, parameters,
                CultureInfo.ReadOnly((CultureInfo)culture.Clone()), printDate, dataRefreshedAt, options,
                _positionedSubreports, (rowCount, cellCount), _acceptedLosses, cancellationToken);
        } catch {
            foreach (var snapshot in snapshots.Values) snapshot.Dispose();
            throw;
        }
    }
}
