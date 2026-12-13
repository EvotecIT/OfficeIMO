using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

public sealed partial class ReportDocument {
    private readonly ReportBoundData? _bound;

    private ReportDocument(ReportDocument source, ReportBoundData bound)
        : this(source.Profile, source._datasets, source._sections, source._defaultCulture, source._printDiagnostic, source.Parameters) {
        SourceMetadata = source.SourceMetadata;
        PageFontDiagnostic = source.PageFontDiagnostic;
        PositionedSubreports = source.PositionedSubreports;
        _bound = bound;
    }

    /// <summary>Returns this report with its data attached, so several saves share one evaluation.</summary>
    /// <remarks>
    /// The rows and settings are copied now; later changes to <paramref name="data"/> have no effect. The subreport resolver
    /// runs once for all saves that use the same culture. Use this to preview a report and then save it, or to write several
    /// formats from the same rows. A single save can take the data directly.
    /// </remarks>
    /// <exception cref="ReportException">The rows exceed the limits in <paramref name="data"/>.</exception>
    public ReportDocument WithData(ReportData data) {
        ArgumentNullException.ThrowIfNull(data);
        return new ReportDocument(this, new ReportBoundData(data.Snapshot(_datasets)));
    }

    /// <summary>Lays the report out and returns its number of pages.</summary>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="WithData"/> or saved in the report.</param>
    /// <param name="cancellationToken">Cancels the evaluation.</param>
    public int CountPages(ReportData? data = null, CancellationToken cancellationToken = default) =>
        Evaluate(ReportOutputs.Pdf, data, null, cancellationToken).PageCount;

    /// <summary>Evaluates a dataset, including the report's filters, sorting and formulas, and returns its rows as a new table.</summary>
    /// <param name="datasetName">The dataset to return, or null when the report has only one.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="WithData"/> or saved in the report.</param>
    /// <param name="cancellationToken">Cancels the evaluation.</param>
    public DataTable ToDataTable(string? datasetName = null, ReportData? data = null, CancellationToken cancellationToken = default) {
        var result = Evaluate(ReportOutputs.Csv, data, null, cancellationToken);
        return result.GetDataset(datasetName ?? OnlyDataset()).Copy();
    }

    /// <summary>The name of the report's only dataset, for outputs that write one dataset and were given no name.</summary>
    internal string OnlyDataset() => DatasetNames.Count == 1 ? DatasetNames[0]
        : throw new ReportException("REPORT_DATASET_REQUIRED", "Report",
            "The report has " + DatasetNames.Count.ToString(CultureInfo.InvariantCulture) + " datasets. Name the one to write.");

    /// <summary>Evaluates what one output needs. Presentation differences are recorded as losses instead of stopping here.</summary>
    internal ReportResult Evaluate(ReportOutputs output, ReportData? data, CultureInfo? culture, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (data is null && _bound is { } bound) return bound.Evaluate(this, output, culture, token);
        var input = data ?? new ReportData();
        return Compile(output, OfficeLossPolicy.Report).Prepare(input, culture, token).Run(token);
    }
}
