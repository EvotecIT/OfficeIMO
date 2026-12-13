using System.Management.Automation;
#if !FRAMEWORK
using OfficeIMO.Printing;
#endif

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Lists system printer queues, or the current state of a named queue. Requires PowerShell 7.6 or newer.</summary>
/// <para>Use Get-OfficePrinterCapability for paper sources, media, duplex, color and resolution details of a queue or IPP printer.</para>
/// <example><summary>Discover queues and trays.</summary><prefix>PS&gt; </prefix>
/// <code>Get-OfficePrinter
/// (Get-OfficePrinterCapability -Name 'Office printer').PaperSources</code></example>
/// <example><summary>Show why a printer stopped, then follow its state until Ctrl+C.</summary><prefix>PS&gt; </prefix>
/// <code>Get-OfficePrinter -Name 'Office printer' -Status
/// Get-OfficePrinter -Name 'ipp://printer.local/ipp/print' -Status -Watch</code></example>
[Cmdlet(VerbsCommon.Get, "OfficePrinter", DefaultParameterSetName = "Printer")]
#if !FRAMEWORK
[OutputType(typeof(PrinterInfo), typeof(PrinterStatus))]
#endif
public sealed class GetOfficePrinterCommand : OfficePrinterCommandBase {
    /// <summary>Printer name patterns for the printer list; Status takes one exact printer name or IPP printer URI, without wildcards.</summary>
    [Parameter(Position = 0, ParameterSetName = "Printer")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Status")]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string[] Name { get; set; } = Array.Empty<string>();

    /// <summary>Return the printer's state (idle, processing or stopped), its reasons such as media-empty, and whether it accepts jobs.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Status")]
    public SwitchParameter Status { get; set; }

    /// <summary>With Status, keep writing the state each time it changes until the command is stopped.</summary>
    [Parameter(ParameterSetName = "Status")]
    public SwitchParameter Watch { get; set; }

    /// <summary>With Watch, seconds between queries.</summary>
    [Parameter(ParameterSetName = "Status")] [ValidateRange(1, 3600)]
    public int PollSeconds { get; set; } = 5;

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
#if FRAMEWORK
        await Task.CompletedTask;
        throw new PlatformNotSupportedException("Printer discovery requires PowerShell 7.6 or newer.");
#else
        var service = CreatePrintService();
        if (Status && (Name.Length != 1 || WildcardPattern.ContainsWildcardCharacters(Name[0])))
            throw new PSArgumentException("Status requires one exact printer name.", nameof(Name));
        if (Status) {
            if (!Watch) {
                WriteObject(await service.GetPrinterStatusAsync(Name[0], CancelToken));
                return;
            }
            try {
                await foreach (PrinterStatus status in service.WatchPrinterAsync(Name[0], TimeSpan.FromSeconds(PollSeconds), CancelToken)) WriteObject(status);
            } catch (OperationCanceledException) when (CancelToken.IsCancellationRequested) {
            }
        } else {
            var patterns = Name.Select(name => new WildcardPattern(name, WildcardOptions.IgnoreCase)).ToArray();
            foreach (var printer in await service.GetPrintersAsync(CancelToken))
                if (patterns.Length == 0 || patterns.Any(pattern => pattern.IsMatch(printer.Name))) WriteObject(printer);
        }
#endif
    }
}
