using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>A loaded report. Loading, evaluating and saving a report never open a data connection.</summary>
/// <remarks>
/// Load one with the format package, for example <c>RdlReport.Load</c> or <c>CrystalReport.Load</c>, then save it with the
/// extension methods of the output packages. Each save takes the rows and parameter values as <see cref="ReportData"/>.
/// Only an explicit <see cref="WithDatabaseAsync"/> asks the host to approve a connection and query.
/// Instances are safe to share between threads.
/// </remarks>
public sealed partial class ReportDocument {
    internal static IReadOnlyList<ReportOutputs> AllOutputs { get; } =
#if NET5_0_OR_GREATER
        Enum.GetValues<ReportOutputs>()
#else
        ((ReportOutputs[])Enum.GetValues(typeof(ReportOutputs)))
#endif
            .Where(static output => output != ReportOutputs.None).ToArray();

    internal const string CrystalPositionedProfile = "Crystal-Classic-PositionedBands";
    internal const ReportOutputs PaginatedOutputs =
        ReportOutputs.Pdf | ReportOutputs.ExcelPages | ReportOutputs.Images | ReportOutputs.HtmlPages;
    internal const ReportOutputs FlowOutputs = ReportOutputs.HtmlResponsive | ReportOutputs.Rtf | ReportOutputs.Word;
    internal const ReportOutputs PresentationOutputs = PaginatedOutputs | FlowOutputs;

    private readonly IReadOnlyList<ReportDataset> _datasets;
    private readonly IReadOnlyList<ReportSection> _sections;
    private readonly CultureInfo _defaultCulture;
    private readonly ReportException? _printDiagnostic;

    internal ReportDocument(string profile, IReadOnlyList<ReportDataset> datasets,
        IReadOnlyList<ReportSection> sections, CultureInfo defaultCulture, ReportException? printDiagnostic = null,
        IReadOnlyList<ReportParameter>? parameters = null) {
        Profile = profile;
        _datasets = datasets;
        _sections = sections;
        _defaultCulture = defaultCulture;
        _printDiagnostic = printDiagnostic;
        DatasetNames = new ReportReadOnlyList<string>(datasets.Select(dataset => dataset.Name));
        Parameters = parameters is null ? Array.Empty<ReportParameter>() : new ReportReadOnlyList<ReportParameter>(parameters);
    }

    /// <summary>Gets the input format and profile identifier recognized by the loader.</summary>
    public string Profile { get; }

    /// <summary>Gets the names of the datasets the report reads its rows from.</summary>
    public IReadOnlyList<string> DatasetNames { get; }

    /// <summary>Gets the parameters the report declares.</summary>
    public IReadOnlyList<ReportParameter> Parameters { get; }

    /// <summary>Creates an empty input table with the column names and types required by a binding.</summary>
    /// <remarks>Columns with no declared type use Object. The table belongs to the caller.</remarks>
    public DataTable CreateDataTable(string datasetName) {
        ArgumentException.ThrowIfNullOrWhiteSpace(datasetName);
        var dataset = _datasets.SingleOrDefault(item => item.Name == datasetName)
            ?? throw new ReportException("REPORT_DATASET_MISSING", datasetName, "The definition does not declare this dataset.");
        var columns = dataset.Fields.Select(field => new KeyValuePair<string, Type>(field.Value,
            dataset.FieldTypes?.TryGetValue(field.Key, out var type) == true ? type : typeof(object)));
        return ReportInputTable.Create(datasetName, columns);
    }

    /// <summary>Projects public properties or dictionary entries onto the declared input columns.</summary>
    /// <remarks>An explicit map must cover every input column. Without one, the definition selects
    /// matching property or key names. Project trusted values before binding an untrusted definition.
    /// The caller owns the table. Row and cell limits apply while enumerating the source.</remarks>
    public DataTable CreateDataTable<[System.Diagnostics.CodeAnalysis.DynamicallyAccessedMembers(
        System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        string datasetName, IEnumerable<T> rows, IReadOnlyDictionary<string, string>? columnMap = null,
        int maxRows = 100_000, int maxCells = 2_000_000, CancellationToken cancellationToken = default) =>
        ReportInputTable.Populate(CreateDataTable(datasetName), rows, columnMap, maxRows, maxCells, cancellationToken);

    // Only the root binding uses saved rows here. Positioned child snapshots belong to their invocation plan.
    internal ReportDocument WithSavedRows(DataTable rows) =>
        new(Profile, [_datasets.Single() with { SavedRows = rows }], _sections, _defaultCulture, _printDiagnostic, Parameters) {
            SourceMetadata = SourceMetadata, PageFontDiagnostic = PageFontDiagnostic, PositionedSubreports = PositionedSubreports
        };

    internal IReadOnlyList<ReportDataset> Datasets => _datasets;
    internal IReadOnlyList<ReportSection> Sections => _sections;
    internal CultureInfo DefaultCulture => _defaultCulture;
    internal ReportException? PrintDiagnostic => _printDiagnostic;
    internal ReportSourceMetadata? SourceMetadata { get; init; }
    internal OfficeDiagnostic? PageFontDiagnostic { get; init; }
    internal ReportPositionedSubreports? PositionedSubreports { get; init; }

    internal ReportPlan Compile(ReportOutputs outputs) => Compile(outputs, OfficeLossPolicy.Fail);

    internal ReportPlan Compile(ReportOutputs outputs, OfficeLossPolicy lossPolicy) {
        const ReportOutputs dataOutputs = ReportOutputs.Json | ReportOutputs.Xml;
        const ReportOutputs supported = PresentationOutputs | ReportOutputs.ExcelData | ReportOutputs.Csv | dataOutputs;
        if (outputs == ReportOutputs.None || (outputs & ~supported) != 0) {
            throw new ArgumentOutOfRangeException(nameof(outputs));
        }
        if (lossPolicy is not (OfficeLossPolicy.Fail or OfficeLossPolicy.Report)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }

        bool presentation = (outputs & PresentationOutputs) != 0;
        if (presentation && _printDiagnostic is { } issue) {
            throw new ReportException(issue.Code, issue.Location, issue.Message, issue.InnerException);
        }

        if ((outputs & ReportOutputs.ExcelData) != 0 && _datasets.Count == 0) {
            throw new ReportException("REPORT_XLSX_EMPTY", "Report", "Tabular export requires a dataset.");
        }
        if ((outputs & ReportOutputs.Csv) != 0 && _datasets.Count == 0) {
            throw new ReportException("REPORT_CSV_EMPTY", "Report", "CSV export requires a dataset.");
        }
        if ((outputs & dataOutputs) != 0 && _datasets.Count == 0) {
            throw new ReportException("REPORT_DATA_EMPTY", "Report", "Data export requires a dataset.");
        }

        var diagnostics = presentation ? DescribeAcceptedLosses(outputs) : Array.Empty<ReportAcceptedLoss>();
        if (lossPolicy == OfficeLossPolicy.Fail && diagnostics.Length != 0) {
            var diagnostic = diagnostics[0].Diagnostic;
            throw new ReportException(diagnostic.Code, diagnostic.Location ?? "Report", diagnostic.Message);
        }
        return new ReportPlan(outputs, _datasets, _sections, _defaultCulture, Parameters,
            presentation ? PositionedSubreports : null, Array.AsReadOnly(diagnostics), lossPolicy);
    }

    /// <summary>Describes the presentation losses for the requested outputs and records which outputs each one affects.</summary>
    private ReportAcceptedLoss[] DescribeAcceptedLosses(ReportOutputs outputs) {
        var children = PositionedSubreports?.Invocations().Select(child => child.Definition).Distinct().ToArray()
            ?? Array.Empty<ReportDocument>();
        IEnumerable<OfficeDiagnostic> Describe(ReportOutputs selected) =>
            DescribePresentationLoss(selected).Concat(children.SelectMany(child => child.DescribePresentationLoss(selected)));

        var perOutput = AllOutputs
            .Where(output => output != 0 && (output & (output - 1)) == 0 && (outputs & output) != 0)
            .Select(output => (Output: output, Diagnostics: Describe(output).ToArray())).ToArray();
        return Describe(outputs).Select(diagnostic => new ReportAcceptedLoss(diagnostic, perOutput
            .Where(entry => entry.Diagnostics.Any(other => SameLoss(other, diagnostic)))
            .Aggregate((ReportOutputs)0, (mask, entry) => mask | entry.Output))).ToArray();
    }

    private static bool SameLoss(OfficeDiagnostic left, OfficeDiagnostic right) =>
        left.Code == right.Code && left.Location == right.Location && left.Message == right.Message;

    private IEnumerable<OfficeDiagnostic> DescribePresentationLoss(ReportOutputs outputs) {
        if ((outputs & PresentationOutputs) == 0) yield break;
        foreach (var section in _sections) {
            foreach (var chart in SectionCharts(section)) yield return chart.Diagnostic;
            foreach (var diagnostic in section.PresentationDiagnostics) yield return diagnostic;
            if ((outputs & PaginatedOutputs) != 0 && section.PaginationDiagnostic is { } pagination) yield return pagination;
            if ((outputs & ReportOutputs.Images) != 0 && section.PageBands is { } bands
                && bands.FirstPageHeader.Concat(bands.Header).Concat(bands.Footer).OfType<ReportPositionedBandItem>()
                    .Any(band => band.Items.Any(item => item.Hyperlink is not null))) {
                yield return new OfficeDiagnostic("REPORT_PNG_HYPERLINK", OfficeDiagnosticSeverity.Warning,
                    "PNG retains the visible page items and omits their clickable links.", "Page",
                    lossKind: OfficeConversionLossKind.Omission);
            }
        }
        var renderedPages = ReportOutputs.Pdf | ReportOutputs.Images | ReportOutputs.HtmlPages;
        var flow = outputs & FlowOutputs;
        if ((flow & ReportOutputs.HtmlResponsive) != 0 && ReportSection.CanPrintReadingTables(_sections)) {
            renderedPages |= ReportOutputs.HtmlResponsive;
            flow &= ~ReportOutputs.HtmlResponsive;
        }
        if ((outputs & renderedPages) != 0 && PageFontDiagnostic is { } font) yield return font;
        if ((outputs & FlowOutputs) != 0 && _sections.Any(section => section.HasDetailColumns)) yield return ReportFlowSection.ColumnLayoutLoss;
        if (flow != 0 && _sections.SelectMany(section => section.Items).OfType<ReportCrossTabItem>()
            .Any(matrix => matrix.Layout.Hierarchy is not null)) {
            yield return ReportFlowSection.HierarchyLoss;
        }
    }

    private static IEnumerable<ReportChartItem> SectionCharts(ReportSection section) =>
        section.Items.OfType<ReportChartItem>().Concat(
            section.PageBands?.FirstPageHeader.OfType<ReportPositionedBandItem>()
                .SelectMany(band => band.Items.OfType<ReportChartItem>())
            ?? Enumerable.Empty<ReportChartItem>());
}
