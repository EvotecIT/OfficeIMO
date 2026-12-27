using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Reads an mbox mailbox, or edits it in a content block that saves it back.</summary>
/// <example>
///   <summary>Read a bounded mailbox and keep the per-message diagnostics.</summary>
///   <code>$mailbox = Open-OfficeEmailMailbox -Path .\Archive.mbox -LoadOptions @{ MaxItems = 5000 } -ReportVariable report
/// $mailbox.Messages.Count</code>
/// </example>
/// <example>
///   <summary>Remove the oldest message and save the mailbox when the block completes.</summary>
///   <code>Open-OfficeEmailMailbox -Path .\Archive.mbox { $null = $_.RemoveMessage($_.Messages[0]) }</code>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeEmailMailbox", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(EmailMailbox), typeof(FileInfo))]
public sealed class OpenOfficeEmailMailboxCommand : OfficeLifecycleCmdlet<EmailMailbox>
{
    private readonly List<OfficeConversionReport?> _reports = new();

    /// <summary>Path to an mbox or mbx file.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact input path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Block that edits the mailbox, available as $_. The file is saved when the block completes; without a block the mailbox is returned.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 0)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Return the saved FileInfo after the block completes.</summary>
    [Parameter]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Accept reductions reported when the block's changes are saved.</summary>
    [Parameter]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Mailbox variant, message limits and size limits, or a hashtable of their properties.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(EmailMailboxLoadOptions)), ValidateNotNull]
    public EmailMailboxLoadOptions? LoadOptions { get; set; }

    /// <summary>Name of a variable that receives the read report with its diagnostics, without the dollar sign. Several mailboxes store an array in pipeline order.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ReportVariable { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath", allowDirectory: false))
            RunDocument(path, false, false, source => Load(source!),
                (document, destination, _) => {
                    var options = new EmailMailboxSaveOptions();
                    OfficeSwitch.ApplyLossPolicy(MyInvocation.BoundParameters, options);
                    return document.Save(destination, options);
                }, saveRefusesLoss: true);
    }

    private EmailMailbox Load(string path) {
        EmailMailboxLoadOptions options = LoadOptions?.Clone() ?? new EmailMailboxLoadOptions();
        OfficeConversionReport? report = null;
        options.OnReport = delivered => report = delivered;
        EmailMailbox document = EmailMailbox.Load(path, options);
        this.WriteLoadWarnings(path, report);
        if (ReportVariable != null) {
            _reports.Add(report);
            SessionState.PSVariable.Set(ReportVariable, _reports.Count == 1 ? report : _reports.ToArray());
        }
        return document;
    }

    /// <inheritdoc />
    protected override void InvokeContent(EmailMailbox document) =>
        Content!.InvokeWithContext(null, new List<PSVariable> { new PSVariable("_", document) });
}
