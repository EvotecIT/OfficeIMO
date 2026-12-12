using System.Management.Automation;
using OfficeIMO.Workflows;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Renders a local RDL or RDLC with JSON bindings to a new PDF or paginated XLSX file.</summary>
/// <example><summary>Save a PDF using local rows.</summary>
/// <code>Export-OfficeReport -LiteralPath ./RegionalSales.rdlc -DataPath ./sales.json -OutputPath ./sales.pdf</code>
/// <para>The JSON file contains a datasets object with one array per named dataset. No queries are run.</para></example>
/// <example><summary>Check the destination before exporting a workbook.</summary>
/// <code>Export-OfficeReport ./RegionalSales.rdlc ./sales.json ./sales.xlsx -WhatIf</code></example>
[Cmdlet(VerbsData.Export, "OfficeReport", SupportsShouldProcess = true, DefaultParameterSetName = "LiteralPath")]
[OutputType(typeof(OfficeReportExportResult))]
public sealed class ExportOfficeReportCommand : AsyncPSCmdlet {
    /// <summary>Local report definition without wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "LiteralPath")]
    [ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = null!;

    /// <summary>JSON file with named datasets.</summary>
    [Parameter(Mandatory = true, Position = 1, ParameterSetName = "LiteralPath")]
    [ValidateNotNullOrEmpty]
    public string DataPath { get; set; } = null!;

    /// <summary>New PDF or XLSX file. An existing file is never replaced.</summary>
    [Parameter(Mandatory = true, Position = 2, ParameterSetName = "LiteralPath")]
    [ValidateNotNullOrEmpty]
    public string OutputPath { get; set; } = null!;

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
        var definition = OfficePath.ResolveInputs(this, new[] { LiteralPath }, true);
        var data = OfficePath.ResolveInputs(this, new[] { DataPath }, true);
        if (definition.Count != 1 || data.Count != 1) return;
        string destination = OfficePath.ResolveOutput(SessionState, OutputPath, directory: false);
        string extension = System.IO.Path.GetExtension(destination);
        if (!string.Equals(extension, ".pdf", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException("Choose a PDF or XLSX destination.");
        if (System.IO.File.Exists(destination) || System.IO.Directory.Exists(destination))
            throw new System.IO.IOException("The report destination already exists.");
        if (!ShouldProcess(destination, "Export report")) return;
        var token = CancelToken;
        var result = await Task.Run(() => OfficeReportExport.Export(definition[0], data[0], destination, token), token)
            .ConfigureAwait(false);
        WriteObject(result);
    }
}
