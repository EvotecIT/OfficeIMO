using System.Management.Automation;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates deterministic mbox writer settings through ordinary PowerShell parameters.</summary>
/// <example>
///   <summary>Write an mboxo mailbox with a reusable per-message policy.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$messageOptions = New-OfficeEmailSaveOptions -IncludeBccHeader
/// $options = New-OfficeEmailMailboxSaveOptions -MessageOptions $messageOptions -Variant Mboxo
/// $mailbox | Save-OfficeEmailMailbox -Path .\Archive.mbox -SaveOptions $options</code>
/// </example>
/// <example>
///   <summary>Write a mailbox with message settings.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$message = New-OfficeEmailSaveOptions -PreserveRawSource
/// $options = New-OfficeEmailMailboxSaveOptions -MessageOptions $message -Variant Mboxrd
/// Save-OfficeEmailMailbox -Document $mailbox -Path .\Archive\copy.mbox -SaveOptions $options</code>
///   <para>Uses the preserved raw source of each message where possible.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeEmailMailboxSaveOptions", DefaultParameterSetName = "Options")]
[OutputType(typeof(EmailMailboxSaveOptions))]
public sealed class NewOfficeEmailMailboxSaveOptionsCommand : PSCmdlet {
    /// <summary>Settings for each message. Their loss and file conflict settings apply to the whole mailbox.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Options")] public EmailSaveOptions? MessageOptions { get; set; }
    /// <summary>Concrete mbox escaping convention to write.</summary>
    [Parameter] public MboxVariant Variant { get; set; } = MboxVariant.Mboxrd;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        EmailSaveOptions message = MessageOptions ?? new EmailSaveOptions();
        WriteObject(new EmailMailboxSaveOptions {
            LossPolicy = message.LossPolicy,
            FileConflict = message.FileConflict,
            MessageOptions = message,
            Variant = Variant
        });
    }
}
