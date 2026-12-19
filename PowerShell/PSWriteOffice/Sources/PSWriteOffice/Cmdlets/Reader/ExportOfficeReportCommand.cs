using System.Collections;
using System.Data;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Workflows;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Exports Crystal Reports, RDL and RDLC files to PDF, Excel, Word, HTML, RTF, CSV, JSON or XML.</summary>
/// <remarks>The report uses the rows you supply, or the rows saved in a Crystal report. No queries are run.
/// ReportVariable receives every difference from the report, or the export fails with FailOnLoss.</remarks>
/// <example><summary>Save a PDF from objects.</summary>
/// <code>$sales = [pscustomobject]@{ Region = 'North'; Amount = 10 }, [pscustomobject]@{ Region = 'South'; Amount = 7.5 }
/// Export-OfficeReport -Path ./RegionalSales.rdlc -OutputPath ./Sales.pdf -Data $sales</code>
/// <para>A report with several datasets takes a hashtable with one entry per dataset name.</para></example>
/// <example><summary>Use rows from a JSON file and open the workbook.</summary>
/// <code>Export-OfficeReport ./RegionalSales.rdlc -OutputPath ./Sales.xlsx -DataPath ./sales.json -Show</code></example>
/// <example><summary>Export a folder of Crystal reports from their saved data.</summary>
/// <code>$key = [IO.File]::ReadAllBytes('./crystal-format.key')
/// Get-ChildItem ./Reports -Filter *.rpt | Export-OfficeReport -OutputDirectory ./Pdf -UseSavedData -FormatKey $key</code>
/// <para>Crystal Reports encrypts saved data with a key that belongs to the file format. The module does not include it.</para></example>
[Cmdlet(VerbsData.Export, "OfficeReport", SupportsShouldProcess = true, DefaultParameterSetName = "Path")]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficeReportCommand : OfficeInputCmdlet {
    private readonly List<string> _inputs = new();

    /// <summary>Destination file for one report. The extension selects the format.</summary>
    [Parameter]
    [ValidateNotNullOrEmpty]
    public string? OutputPath { get; set; }

    /// <summary>Destination folder for one or more reports. Each file keeps its report name.</summary>
    [Parameter]
    [ValidateNotNullOrEmpty]
    public string? OutputDirectory { get; set; }

    /// <summary>File format written to OutputDirectory.</summary>
    [Parameter]
    [ValidateSet("pdf", "xlsx", "docx", "html", "rtf", "csv", "json", "xml")]
    public string Format { get; set; } = "pdf";

    /// <summary>Rows for the report: objects, a DataTable, a DataSet, or a hashtable of rows by dataset name.</summary>
    [Parameter]
    [ValidateNotNull]
    public object? Data { get; set; }

    /// <summary>JSON file with rows by dataset name, and optionally parameter values.</summary>
    [Parameter]
    [ValidateNotNullOrEmpty]
    public string? DataPath { get; set; }

    /// <summary>Report parameter values by name.</summary>
    [Parameter]
    [ValidateNotNull]
    public Hashtable? Parameter { get; set; }

    /// <summary>Use the rows saved in a Crystal report. Needs FormatKey.</summary>
    [Parameter]
    public SwitchParameter UseSavedData { get; set; }

    /// <summary>The 16-byte key that decrypts encrypted Crystal reports. The module does not include it.</summary>
    [Parameter]
    [ValidateCount(16, 16)]
    public byte[]? FormatKey { get; set; }

    /// <summary>Dataset written to a CSV file. Required when the report has several.</summary>
    [Parameter]
    [ValidateNotNullOrEmpty]
    public string? DatasetName { get; set; }

    /// <summary>Excel workbook content: rows as tables, or one worksheet per report page.</summary>
    [Parameter]
    public ReportExcelLayout ExcelLayout { get; set; }

    /// <summary>HTML layout: the report pages, or content that adapts to the window.</summary>
    [Parameter]
    public ReportHtmlLayout HtmlLayout { get; set; }

    /// <summary>Fail instead of listing differences from the report in -ReportVariable.</summary>
    [Parameter]
    public SwitchParameter FailOnLoss { get; set; }

    /// <summary>Refuse to replace an existing file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Open each exported file in its default application.</summary>
    [Parameter]
    public SwitchParameter Show { get; set; }

    /// <summary>Variable that receives the conversion report. Several exports give it one report each.</summary>
    [Parameter]
    public string? ReportVariable { get; set; }

    /// <summary>Return each written file.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override Task ProcessRecordAsync() {
        _inputs.AddRange(ResolveInputs());
        return Task.CompletedTask;
    }

    /// <inheritdoc />
    protected override async Task EndProcessingAsync() {
        if (OutputPath == null == (OutputDirectory == null)) throw new PSArgumentException("Choose OutputPath or OutputDirectory.");
        if (_inputs.Count == 0) return;
        if (OutputPath != null && _inputs.Count != 1) throw new PSArgumentException("OutputPath names one file. Use OutputDirectory for several reports.");
        var options = new OfficeReportExportOptions {
            Data = Data == null ? null : ReadDatasets(Data), Parameters = ReadParameters(), Crystal = { UseSavedData = UseSavedData, FormatKey = FormatKey },
            DatasetName = DatasetName, ExcelLayout = ExcelLayout, HtmlLayout = HtmlLayout
        };
        var conversion = new OfficeConversionOptions {
            RouteOptions = options, LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
            FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace
        };
        string[] formats = OfficeConversionCapabilityCatalog.FindBySourceExtension(".rdl")
            .Where(route => route.Id.StartsWith("report-", StringComparison.Ordinal))
            .Select(route => route.TargetExtension.TrimStart('.')).ToArray();
        if (DataPath != null) {
            var file = OfficePath.ResolveInputs(this, new[] { DataPath }, literal: true);
            if (file.Count != 1) return;
            options.DataPath = file[0];
        }

        var work = new List<(string Input, string Output)>();
        var destinations = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string input in _inputs) {
            string output = OutputPath != null ? OfficePath.ResolveOutput(SessionState, OutputPath, directory: false)
                : System.IO.Path.Combine(OfficePath.ResolveOutput(SessionState, OutputDirectory!, directory: true),
                    System.IO.Path.GetFileNameWithoutExtension(input) + "." + Format);
            if (!formats.Contains(System.IO.Path.GetExtension(output).TrimStart('.').ToLowerInvariant(), StringComparer.Ordinal))
                throw new PSArgumentException("Choose a destination ending in ." + string.Join(", .", formats) + ".");
            if (!destinations.Add(output)) throw new PSArgumentException("Two reports have the same destination: " + output);
            OfficePath.ValidateDestination(output, NoClobber);
            if (ShouldProcess(output, "Export report")) work.Add((input, output));
        }
        OfficeWorkflow.RegisterConversions();
        var reports = new OfficeConversionReport?[work.Count];
        await RunBatchAsync(work.Select((item, index) => (item.Input, item.Output, Index: index)), async (item, token) => {
            System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(item.Output)!);
            var report = await OfficeConverter.ConvertAsync(item.Input, item.Output, conversion, token).ConfigureAwait(false);
            if (Show) FileOpenService.Open(report.OutputPath!);
            reports[item.Index] = report;
            return PassThru ? new FileInfo(report.OutputPath!) : null;
        }, "Exporting reports").ConfigureAwait(false);
        if (string.IsNullOrWhiteSpace(ReportVariable)) return;
        var written = reports.OfType<OfficeConversionReport>().ToArray();
        SessionState.PSVariable.Set(ReportVariable, written.Length == 1 ? written[0] : written);
    }

    private Dictionary<string, object?>? ReadParameters() => Parameter?.Cast<DictionaryEntry>().ToDictionary(
        entry => LanguagePrimitives.ConvertTo<string>(entry.Key), entry => (object?)(entry.Value is PSObject wrapped ? wrapped.BaseObject : entry.Value),
        StringComparer.Ordinal);

    // Property getters can run script, so rows are read here on the pipeline thread and not by the background work.
    private static Dictionary<string, IEnumerable<IReadOnlyDictionary<string, object?>>> ReadDatasets(object data) {
        var datasets = new Dictionary<string, IEnumerable<IReadOnlyDictionary<string, object?>>>(StringComparer.Ordinal);
        object value = data is PSObject wrapped && wrapped.BaseObject is not PSCustomObject ? wrapped.BaseObject : data;
        if (value is DataSet set) {
            foreach (DataTable table in set.Tables) datasets.Add(table.TableName, ReadRows(table));
        } else if (value is IDictionary named && named.Count > 0 && named.Values.Cast<object?>().All(IsRowCollection)) {
            foreach (DictionaryEntry entry in named) datasets.Add(LanguagePrimitives.ConvertTo<string>(entry.Key), ReadRows(entry.Value!));
        } else {
            datasets.Add(string.Empty, ReadRows(value));
        }
        return datasets;
    }

    private static bool IsRowCollection(object? value) {
        object? item = value is PSObject wrapped ? wrapped.BaseObject : value;
        return item is DataTable or IDictionary or PSCustomObject || item is IEnumerable and not string;
    }

    private static List<IReadOnlyDictionary<string, object?>> ReadRows(object source) {
        object value = source is PSObject wrapped && wrapped.BaseObject is not PSCustomObject ? wrapped.BaseObject : source;
        IEnumerable items = value is DataTable table ? table.Rows : value is IEnumerable list and not (string or IDictionary) ? list : new[] { value };
        var rows = new List<IReadOnlyDictionary<string, object?>>();
        foreach (object? item in items) {
            if (PowerShellObjectNormalizer.NormalizeItem(item) is not IEnumerable<KeyValuePair<string, object?>> fields)
                throw new PSArgumentException("Each report row must be an object or a hashtable.", nameof(Data));
            var row = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (var field in fields) row[field.Key] = field.Value;
            rows.Add(row);
        }
        return rows;
    }
}
