using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>A report definition with no open data connections or active run state.</summary>
public sealed class ReportDefinition {
    internal const string CrystalPositionedProfile = "Crystal-Classic-PositionedBands";
    internal const ReportOutputs PaginatedOutputs =
        ReportOutputs.Pdf | ReportOutputs.LayoutXlsx | ReportOutputs.Png | ReportOutputs.FixedHtml;
    internal const ReportOutputs FlowOutputs = ReportOutputs.FlowHtml | ReportOutputs.Rtf | ReportOutputs.Docx;
    internal const ReportOutputs PresentationOutputs = PaginatedOutputs | FlowOutputs;

    private readonly IReadOnlyList<ReportDataset> _datasets;
    private readonly IReadOnlyList<ReportSection> _sections;
    private readonly CultureInfo _defaultCulture;
    private readonly ReportException? _printDiagnostic;

    internal ReportDefinition(string profile, IReadOnlyList<ReportDataset> datasets,
        IReadOnlyList<ReportSection> sections, CultureInfo defaultCulture, ReportException? printDiagnostic = null,
        IReadOnlyList<ReportParameter>? parameters = null) {
        Profile = profile;
        _datasets = datasets;
        _sections = sections;
        _defaultCulture = defaultCulture;
        _printDiagnostic = printDiagnostic;
        DatasetNames = Array.AsReadOnly(datasets.Select(dataset => dataset.Name).ToArray());
        Parameters = parameters is null ? Array.Empty<ReportParameter>() : Array.AsReadOnly(parameters.ToArray());
    }

    /// <summary>Gets the input format and profile identifier recognized by the importer.</summary>
    public string Profile { get; }

    /// <summary>Gets the names of the data bindings the report expects.</summary>
    public IReadOnlyList<string> DatasetNames { get; }

    /// <summary>Gets the parameters declared by the recognized report profile.</summary>
    public IReadOnlyList<ReportParameter> Parameters { get; }

    internal IReadOnlyList<ReportDataset> Datasets => _datasets;
    internal IReadOnlyList<ReportSection> Sections => _sections;
    internal CultureInfo DefaultCulture => _defaultCulture;
    internal ReportException? PrintDiagnostic => _printDiagnostic;
    internal ReportSourceMetadata? SourceMetadata { get; init; }
    internal ReportPositionedSubreports? PositionedSubreports { get; init; }

    /// <summary>Validates the requested outputs and creates an immutable plan for independent runs.</summary>
    public ReportPlan Compile(ReportOutputs outputs) {
        const ReportOutputs dataOutputs = ReportOutputs.DataJson | ReportOutputs.DataXml;
        const ReportOutputs supported = PresentationOutputs | ReportOutputs.TabularXlsx | ReportOutputs.Csv | dataOutputs;
        if (outputs == 0 || (outputs & ~supported) != 0) {
            throw new ArgumentOutOfRangeException(nameof(outputs));
        }

        if ((outputs & PresentationOutputs) != 0 && _printDiagnostic is { } issue) {
            throw new ReportException(issue.Code, issue.Location, issue.Message, issue.InnerException);
        }

        if ((outputs & ReportOutputs.TabularXlsx) != 0 && _datasets.Count == 0) {
            throw new ReportException("REPORT_XLSX_EMPTY", "Report", "Tabular export requires a dataset.");
        }
        if ((outputs & ReportOutputs.Csv) != 0 && _datasets.Count == 0) {
            throw new ReportException("REPORT_CSV_EMPTY", "Report", "CSV export requires a dataset.");
        }
        if ((outputs & dataOutputs) != 0 && _datasets.Count == 0) {
            throw new ReportException("REPORT_DATA_EMPTY", "Report", "Data export requires a dataset.");
        }

        return new ReportPlan(outputs, _datasets, _sections, _defaultCulture, Parameters,
            (outputs & PresentationOutputs) != 0 ? PositionedSubreports : null);
    }
}
