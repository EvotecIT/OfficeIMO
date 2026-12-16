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
/// <example>
///   <summary>Rewrite an archive in mboxrd format.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$mailbox = Open-OfficeEmailMailbox -Path .\Archive\support.mbox
/// $options = New-OfficeEmailMailboxSaveOptions -Variant Mboxrd
/// Save-OfficeEmailMailbox -Document $mailbox -Path .\Archive\support-mboxrd.mbox -SaveOptions $options -PassThru</code>
///   <para>Saves a copy that quotes From lines unambiguously for long-term storage.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeEmailMailbox", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeEmailMailboxCommand : OfficeSaveCmdlet {
    /// <summary>Document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public EmailMailbox Document { get; set; } = null!;

    /// <summary>Destination file. Defaults to the document's associated path.</summary>
    [Parameter(Position = 0), ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Optional mailbox variant, envelope, and output limits.</summary>
    [Parameter]
    public EmailMailboxSaveOptions? SaveOptions { get; set; }

    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string output = SavePath(Path, Document.FilePath);
        EmailMailboxSaveOptions options = SaveOptions?.Clone() ?? new EmailMailboxSaveOptions();
        ApplySavePolicies(options, SaveOptions);
        SaveDocument(output, "Save mbox mailbox", () => Document.Save(output, options));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
