using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates an mbox mailbox, or builds one in a content block and saves it.</summary>
/// <para>Without a content block the new mailbox is returned. With one, the mailbox is available as $_ and is saved to Path when the block completes.</para>
/// <example>
///   <summary>Collect saved messages into one mailbox.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeEmailMailbox -Path .\Archive.mbox {
///     $mailbox = $_
///     Get-ChildItem .\Messages -Filter *.eml | ForEach-Object {
///         $null = $mailbox.AddMessage([OfficeIMO.Email.EmailMailboxEntry]::new((Open-OfficeEmail -LiteralPath $_.FullName)))
///     }
/// }</code>
/// </example>
/// <example>
///   <summary>Start a mailbox in memory.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$mailbox = New-OfficeEmailMailbox
/// try { $mailbox | Save-OfficeEmailMailbox -Path ./Archive.mbox }
/// finally { $mailbox | Close-OfficeEmailMailbox }</code>
///   <para>Chooses the file name when saving the mailbox.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeEmailMailbox", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(EmailMailbox), typeof(FileInfo))]
public sealed class NewOfficeEmailMailboxCommand : OfficeLifecycleCmdlet<EmailMailbox> {
    /// <summary>Destination file; required with a content block.</summary>
    [Parameter(Position = 0, ParameterSetName = "Live")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Content")]
    public string? Path { get; set; }

    /// <summary>Block that fills in the mailbox, available as $_. The mailbox is saved when the block completes.</summary>
    [Parameter(Mandatory = true, Position = 1, ParameterSetName = "Content"), ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Accept reductions reported when the mailbox is saved.</summary>
    [Parameter(ParameterSetName = "Content")]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Return the saved FileInfo after the block completes.</summary>
    [Parameter(ParameterSetName = "Content")]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Replace an existing file at Path.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        RunDocument(Path, true, Force, path => path == null ? new EmailMailbox() : EmailMailbox.Create(path),
            (document, path, allowLoss) => document.Save(path, new EmailMailboxSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }));
    }

    /// <inheritdoc />
    protected override void InvokeContent(EmailMailbox document) =>
        Content!.InvokeWithContext(null, new List<PSVariable> { new PSVariable("_", document) });
}
