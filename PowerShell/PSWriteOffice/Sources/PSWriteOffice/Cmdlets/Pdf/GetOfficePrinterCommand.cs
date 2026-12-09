using System.Management.Automation;
#if !FRAMEWORK
using OfficeIMO.Workflows;
using PSWriteOffice.Services.Pdf;
#endif

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Lists system printer queues, or the paper sources or current state of a named queue. Requires PowerShell 7.6 or newer.</summary>
/// <para>Use Get-OfficePrinterCapability for media, duplex, color and resolution details of a queue or IPP printer.</para>
/// <example><summary>Discover queues and trays.</summary><prefix>PS&gt; </prefix>
/// <code>Get-OfficePrinter
/// Get-OfficePrinter -Name 'Office printer' -PaperSource</code></example>
/// <example><summary>Show why a printer stopped, then follow its state until Ctrl+C.</summary><prefix>PS&gt; </prefix>
/// <code>Get-OfficePrinter -Name 'Office printer' -Status
/// Get-OfficePrinter -Name 'ipp://printer.local/ipp/print' -Status -Watch</code></example>
[Cmdlet(VerbsCommon.Get, "OfficePrinter", DefaultParameterSetName = "Printer")]
#if !FRAMEWORK
[OutputType(typeof(PdfPrinterInfo), typeof(PdfPaperSourceInfo), typeof(PdfPrinterStatus))]
#endif
public sealed class GetOfficePrinterCommand : AsyncPSCmdlet {
    /// <summary>Printer name patterns for the printer list; PaperSource and Status take one exact printer name or IPP printer URI, without wildcards.</summary>
    [Parameter(Position = 0, ParameterSetName = "Printer")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "PaperSource")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Status")]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string[] Name { get; set; } = Array.Empty<string>();

    /// <summary>List paper sources of the single printer selected by Name.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "PaperSource")]
    public SwitchParameter PaperSource { get; set; }

    /// <summary>Return the printer's state (idle, processing or stopped), its reasons such as media-empty, and whether it accepts jobs.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Status")]
    public SwitchParameter Status { get; set; }

    /// <summary>With Status, keep writing the state each time it changes until the command is stopped.</summary>
    [Parameter(ParameterSetName = "Status")]
    public SwitchParameter Watch { get; set; }

    /// <summary>With Watch, seconds between queries.</summary>
    [Parameter(ParameterSetName = "Status")] [ValidateRange(1, 3600)]
    public int PollSeconds { get; set; } = 5;

    /// <summary>User name and password for printers that ask for HTTP Basic or Digest authentication. Basic is sent only over ipps:// or to the CUPS scheduler on this computer.</summary>
    [Parameter(ParameterSetName = "PaperSource")] [Parameter(ParameterSetName = "Status")] [System.Management.Automation.Credential]
    public PSCredential? Credential { get; set; }

    /// <summary>SHA-256 fingerprints of self-signed ipps:// printer certificates to trust, as shown in the error for an untrusted certificate.</summary>
    [Parameter(ParameterSetName = "PaperSource")] [Parameter(ParameterSetName = "Status")]
    public string[]? TrustedCertificateFingerprint { get; set; }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
#if FRAMEWORK
        await Task.CompletedTask;
        throw new PlatformNotSupportedException("Printer discovery requires PowerShell 7.6 or newer.");
#else
        var service = PdfPrinterServices.Create(Credential, TrustedCertificateFingerprint);
        if ((PaperSource || Status) && (Name.Length != 1 || WildcardPattern.ContainsWildcardCharacters(Name[0])))
            throw new PSArgumentException((PaperSource ? "PaperSource" : "Status") + " requires one exact printer name.", nameof(Name));
        if (Status) {
            if (!Watch) {
                WriteObject(await service.GetPrinterStatusAsync(Name[0], CancelToken));
                return;
            }
            try {
                await foreach (PdfPrinterStatus status in service.WatchPrinterAsync(Name[0], TimeSpan.FromSeconds(PollSeconds), CancelToken)) WriteObject(status);
            } catch (OperationCanceledException) when (CancelToken.IsCancellationRequested) {
            }
        } else if (PaperSource) {
            foreach (var source in (await service.GetCapabilitiesAsync(Name[0], CancelToken)).PaperSources) WriteObject(source);
        } else {
            var patterns = Name.Select(name => new WildcardPattern(name, WildcardOptions.IgnoreCase)).ToArray();
            foreach (var printer in await service.GetPrintersAsync(CancelToken))
                if (patterns.Length == 0 || patterns.Any(pattern => pattern.IsMatch(printer.Name))) WriteObject(printer);
        }
#endif
    }
}
