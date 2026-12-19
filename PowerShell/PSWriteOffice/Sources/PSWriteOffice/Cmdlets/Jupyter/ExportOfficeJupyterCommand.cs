using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Import;
using OfficeIMO.Jupyter.Excel;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Extracts the PowerShell source of a live notebook to a .ps1 script, or writes a saved structured output to .csv or .xlsx.</summary>
/// <para>The command never runs cells and leaves an existing destination unchanged if the export fails. To render a notebook as PDF, HTML, Markdown or Word, use Convert-OfficeDocument.</para>
/// <example><summary>Extract PowerShell source without running the notebook.</summary><code>
/// $notebook | Export-OfficeJupyter -Path ./lab.ps1 -FailOnLoss
/// </code></example>
/// <example><summary>See what a script export leaves out.</summary><code>
/// $notebook | Export-OfficeJupyter -Path ./lab.ps1 -ReportVariable report
/// $report.Diagnostics
/// </code></example>
/// <example><summary>Export the first saved inline table with rows from the third cell.</summary><code>
/// $tableMime = 'application/vnd.dataresource+json'
/// $notebook | Get-OfficeJupyterCell -Index 3 | Get-OfficeJupyterOutput |
///     Where-Object {
///         if (-not $_.Data.ContainsKey($tableMime)) { return $false }
///         $resource = $_.Data[$tableMime]
///         $schema = $fields = $rows = $resource
///         if ($resource.ValueKind -ne 'Object' -or
///             -not $resource.TryGetProperty('schema', [ref]$schema) -or $schema.ValueKind -ne 'Object' -or
///             -not $schema.TryGetProperty('fields', [ref]$fields) -or $fields.ValueKind -ne 'Array' -or
///             $fields.GetArrayLength() -eq 0 -or
///             -not $resource.TryGetProperty('data', [ref]$rows) -or $rows.ValueKind -ne 'Array' -or
///             $rows.GetArrayLength() -eq 0) { return $false }
///         foreach ($row in $rows.EnumerateArray()) {
///             if ($row.ValueKind -ne 'Object') { return $false }
///         }
///         $true
///     } |
///     Select-Object -First 1 |
///     Export-OfficeJupyter -Path ./results.xlsx
/// </code><para>This example skips file references and tables without rows. The exporter validates the schema and cell values.</para></example>
[Cmdlet(VerbsData.Export, "OfficeJupyter", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficeJupyterCommand : AsyncPSCmdlet {
    /// <summary>Live notebook whose PowerShell source is written to a .ps1 script.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <summary>Selected saved output containing an inline structured data resource.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "SavedTable"), ValidateNotNull]
    public JupyterOutput Output { get; set; } = null!;

    /// <summary>Output file: .ps1 for a notebook, .csv or .xlsx for a saved structured output.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Reject a script export that reports fidelity loss before publishing a file.</summary>
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter FailOnLoss { get; set; }

    /// <summary>Refuse to replace an existing destination.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Variable that receives the conversion report.</summary>
    [Parameter]
    public string? ReportVariable { get; set; }

    /// <summary>Return the written file.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
        string destination = OfficePath.ResolveOutput(SessionState, Path, directory: false);
        string extension = System.IO.Path.GetExtension(destination).ToLowerInvariant();
        var write = ParameterSetName == "SavedTable" ? CaptureTableExport(extension) : CaptureDocumentExport(extension);
        if (!ShouldProcess(destination, "Export notebook content")) return;
        if (!string.IsNullOrWhiteSpace(ReportVariable)) SessionState.PSVariable.Set(ReportVariable, null);

        try {
            OfficePath.ValidateDestination(destination, NoClobber.IsPresent);
            OfficeConversionReport? report = null;
            await OfficeFile.WriteAsync(destination, async (stream, token) => {
                report = await write(stream, token).ConfigureAwait(false);
            }, NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace, CancelToken).ConfigureAwait(false);
            if (!string.IsNullOrWhiteSpace(ReportVariable)) SessionState.PSVariable.Set(ReportVariable, report!.WithOutputPath(destination));
            if (PassThru) WriteObject(new FileInfo(destination));
        } catch (Exception error) when (error is not (OperationCanceledException or PipelineStoppedException or ActionPreferenceStopException)) {
            WriteError(OfficeError.Create(error, "notebook-export-failed", destination));
        }
    }

    private Func<Stream, CancellationToken, Task<OfficeConversionReport>> CaptureTableExport(string extension) {
        JupyterOutput output = Output;
        return extension switch {
            ".csv" => (stream, token) => Task.FromResult(output.SaveAsCsv(stream, cancellationToken: token)),
            ".xlsx" => (stream, token) => Task.FromResult(output.SaveAsExcel(stream, cancellationToken: token)),
            _ => throw new PSArgumentException("Export a saved structured output to .csv or .xlsx.")
        };
    }

    private Func<Stream, CancellationToken, Task<OfficeConversionReport>> CaptureDocumentExport(string extension) {
        if (extension != ".ps1")
            throw new PSArgumentException("Export a notebook to a .ps1 script. Use Convert-OfficeDocument to render it as PDF, HTML, Markdown or Word.");
        JupyterDocument document = Document;
        var options = new JupyterPowerShellExportOptions { LossPolicy = FailOnLoss.IsPresent ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report };
        return (stream, token) => document.SaveAsPowerShellAsync(stream, options, token);
    }
}
