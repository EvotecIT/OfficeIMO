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

    /// <summary>Returns this report with its data attached. Every save, page count and dataset read uses the attached data.</summary>
    /// <remarks>
    /// The rows and settings are copied now; later changes to <paramref name="data"/> have no effect, and the report this is called
    /// on keeps its own data. Saves of the returned report share one evaluation: the subreport resolver runs once for all saves that
    /// use the same culture. Without attached data, a report uses the rows saved in it, if any.
    /// </remarks>
    /// <exception cref="OfficeLimitExceededException">The rows exceed the limits in <paramref name="data"/>.</exception>
    public ReportDocument WithData(ReportData data) {
        ArgumentNullException.ThrowIfNull(data);
        return new ReportDocument(this, new ReportBoundData(data.Snapshot(_datasets)));
    }

    /// <summary>Lays the report out and returns its number of pages.</summary>
    /// <param name="cancellationToken">Cancels the evaluation.</param>
    /// <remarks>The report uses the data attached by <see cref="WithData"/> or, without it, the rows saved in the report.</remarks>
    public int CountPages(CancellationToken cancellationToken = default) =>
        Evaluate(ReportOutputs.Pdf, null, cancellationToken).PageCount;

    /// <summary>Evaluates a dataset, including the report's filters, sorting and formulas, and returns its rows as a new table.</summary>
    /// <param name="datasetName">The dataset to return, or null when the report has only one.</param>
    /// <param name="cancellationToken">Cancels the evaluation.</param>
    /// <remarks>The report uses the data attached by <see cref="WithData"/> or, without it, the rows saved in the report.</remarks>
    public DataTable ToDataTable(string? datasetName = null, CancellationToken cancellationToken = default) {
        var result = Evaluate(ReportOutputs.Csv, null, cancellationToken);
        return result.GetDataset(datasetName ?? OnlyDataset()).Copy();
    }

    /// <summary>The name of the report's only dataset, for outputs that write one dataset and were given no name.</summary>
    internal string OnlyDataset() => DatasetNames.Count == 1 ? DatasetNames[0]
        : throw new ReportException("REPORT_DATASET_REQUIRED", "Report",
            "The report has " + DatasetNames.Count.ToString(CultureInfo.InvariantCulture) + " datasets. Name the one to write.");

    /// <summary>Evaluates what one output needs. Presentation differences are recorded as losses instead of stopping here.</summary>
    internal ReportResult Evaluate(ReportOutputs output, CultureInfo? culture, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (_bound is { } bound) return bound.Evaluate(this, output, culture, token);
        return Compile(output, OfficeLossPolicy.Report).Prepare(new ReportData(), culture, token).Run(token);
    }
}
