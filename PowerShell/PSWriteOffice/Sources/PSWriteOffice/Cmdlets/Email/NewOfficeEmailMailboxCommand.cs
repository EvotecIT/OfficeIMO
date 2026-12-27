using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates an mbox mailbox, or builds one in a content block and saves it.</summary>
/// <para>Without a content block the new mailbox is returned. With one, the mailbox is available as $_ and is saved to Path when the block completes.</para>
/// <example>
///   <summary>Collect saved messages into one mailbox.</summary>
///   <code>New-OfficeEmailMailbox -Path .\Archive.mbox {
///     $mailbox = $_
///     Get-ChildItem .\Messages -Filter *.eml | ForEach-Object {
///         $null = $mailbox.AddMessage([OfficeIMO.Email.EmailMailboxEntry]::new((Open-OfficeEmail -LiteralPath $_.FullName)))
///     }
/// }</code>
/// </example>
/// <example>
///   <summary>Start a mailbox in memory.</summary>
///   <code>$mailbox = New-OfficeEmailMailbox
/// try { $mailbox | Save-OfficeEmailMailbox -Path ./Archive.mbox }
/// finally { $mailbox | Close-OfficeEmailMailbox }</code>
///   <para>Chooses the file name when saving the mailbox.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeEmailMailbox", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(EmailMailbox), typeof(FileInfo))]
public sealed class NewOfficeEmailMailboxCommand : OfficeNewLifecycleCmdlet<EmailMailbox> {
    /// <summary>Replace an existing file at Path.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <summary>Save options for the content block, or a hashtable of their properties. -AllowLoss overrides their loss policy.</summary>
    [Parameter(ParameterSetName = "Content"), OfficeOptionsTransformation(typeof(EmailMailboxSaveOptions)), ValidateNotNull]
    public EmailMailboxSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        RunDocument(Path, true, Force, path => path == null ? EmailMailbox.Create() : EmailMailbox.Create(path),
            (document, path, _) => {
                var options = SaveOptions?.Clone() ?? new EmailMailboxSaveOptions();
                OfficeSwitch.ApplyLossPolicy(MyInvocation.BoundParameters, options);
                return document.Save(path, options);
            }, saveOptions: SaveOptions, saveRefusesLoss: true);
    }

    /// <inheritdoc />
    protected override void InvokeContent(EmailMailbox document) =>
        Content!.InvokeWithContext(null, new List<PSVariable> { new PSVariable("_", document) });
}
