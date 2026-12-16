using System.Management.Automation;
#if !FRAMEWORK
using OfficeIMO.Printing;
#endif

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Cancels a print job submitted with Send-OfficePrintJob and returns its state afterwards. Requires PowerShell 7.6 or newer.</summary>
/// <para>A job that has already finished is reported unchanged. Pages the printer has already received may still print.</para>
/// <example><summary>Cancel a submitted job.</summary><prefix>PS&gt; </prefix>
/// <code>Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' | Stop-OfficePrintJob</code></example>
/// <example>
///   <summary>Preview cancellation of an existing job.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Stop-OfficePrintJob -PrinterName Reception -JobId 42 -WhatIf</code>
///   <para>Shows the job selected for cancellation without stopping it.</para>
/// </example>
[Cmdlet(VerbsLifecycle.Stop, "OfficePrintJob", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium, DefaultParameterSetName = "Default")]
#if !FRAMEWORK
[OutputType(typeof(PrintJobStatus))]
#endif
public sealed class StopOfficePrintJobCommand : OfficePrinterCommandBase {
    /// <summary>The printer queue name or IPP URI from the receipt.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipelineByPropertyName = true)]
    [ValidateNotNullOrEmpty]
    public string PrinterName { get; set; } = string.Empty;

    /// <summary>The job identifier from the receipt.</summary>
    [Parameter(Mandatory = true, Position = 1, ValueFromPipelineByPropertyName = true)]
    [ValidateNotNullOrEmpty]
    public string JobId { get; set; } = string.Empty;

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
#if FRAMEWORK
        await Task.CompletedTask;
        throw new PlatformNotSupportedException("Print job tracking requires PowerShell 7.6 or newer.");
#else
        if (!ShouldProcess(PrinterName, "Cancel print job " + JobId)) return;
        WriteObject(await CreatePrintService().CancelJobAsync(PrinterName, JobId, CancelToken));
#endif
    }
}
