using System.Management.Automation;
#if !FRAMEWORK
using OfficeIMO.Printing;
#endif

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Reports the media, paper sources, duplex, color, resolution and copy capabilities of a printer queue or IPP printer. Requires PowerShell 7.6 or newer.</summary>
/// <para>Name accepts an installed queue name or an ipp:// or ipps:// printer URI. Reading capabilities does not change printer settings.</para>
/// <example><summary>Read the capabilities of a queue and of an IPP printer.</summary><prefix>PS&gt; </prefix>
/// <code>Get-OfficePrinterCapability -Name 'Office printer'
/// Get-OfficePrinterCapability -Name 'ipp://printer.local/ipp/print'</code></example>
/// <example>
///   <summary>Compare duplex support.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>'Finance-HP', 'Reception' | ForEach-Object {
///     $printer = Get-OfficePrinterCapability -Name $_
///     [pscustomobject]@{ Printer = $_; Duplex = $printer.SupportsDuplex }
/// }</code>
///   <para>Checks each printer before routing a two-sided job.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficePrinterCapability", DefaultParameterSetName = "Default")]
#if !FRAMEWORK
[OutputType(typeof(PrinterCapabilities))]
#endif
public sealed class GetOfficePrinterCapabilityCommand : OfficePrinterCommandBase {
    /// <summary>Printer queue name or IPP printer URI.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipelineByPropertyName = true)]
    [ValidateNotNullOrEmpty]
    public string Name { get; set; } = string.Empty;

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
#if FRAMEWORK
        await Task.CompletedTask;
        throw new PlatformNotSupportedException("Printer discovery requires PowerShell 7.6 or newer.");
#else
        WriteObject(await CreatePrintService().GetCapabilitiesAsync(Name, CancelToken));
#endif
    }
}
