using System.Management.Automation;
using OfficeIMO.Email;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Saves a native mbox mailbox with output diagnostics.</summary>
/// <example>
///   <summary>Save an mboxrd mailbox and return its diagnostics.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailMailboxSaveOptions -Variant Mboxrd
/// $mailbox | Save-OfficeEmailMailbox -Path .\Archive.mbox -SaveOptions $options -ReportVariable report
/// $report.NativeDiagnostics</code>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeEmailMailbox", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeEmailMailboxCommand : OfficeSaveCmdlet {
    /// <summary>Document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public EmailMailbox Document { get; set; } = null!;

    /// <summary>Destination mbox path.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Path { get; set; } = string.Empty;

    /// <summary>Optional mailbox variant, envelope, and output limits.</summary>
    [Parameter]
    public EmailMailboxSaveOptions? SaveOptions { get; set; }

    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string output = ResolveOutputPath(Path);
        EmailMailboxSaveOptions options = SaveOptions?.Clone() ?? new EmailMailboxSaveOptions();
        if (MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss))) options.LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        if (NoClobber.IsPresent) options.FileConflict = FileConflict;
        SaveDocument(output, "Save mbox mailbox", () => Document.Save(output, options));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
