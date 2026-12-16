using System.Management.Automation;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates bounded mbox reader settings through ordinary PowerShell parameters.</summary>
/// <example>
///   <summary>Read a bounded mailbox with a reusable per-message policy.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$messageOptions = New-OfficeEmailLoadOptions -NoAttachmentContent
/// $options = New-OfficeEmailMailboxLoadOptions -MessageOptions $messageOptions -MaxMessageCount 5000
/// Open-OfficeEmailMailbox -Path .\Archive.mbox -LoadOptions $options -ReportVariable report</code>
/// </example>
/// <example>
///   <summary>Read a large archive safely.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$message = New-OfficeEmailLoadOptions -NoAttachmentContent -MaxInputBytes 25MB
/// $options = New-OfficeEmailMailboxLoadOptions -MessageOptions $message -MaxInputBytes 2GB -Variant Auto
/// Open-OfficeEmailMailbox -Path .\Archive\2025.mbox -LoadOptions $options -ReportVariable report</code>
///   <para>Combines per-message limits with a mailbox size cap.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeEmailMailboxLoadOptions", DefaultParameterSetName = "Options")]
[OutputType(typeof(EmailMailboxLoadOptions))]
public sealed class NewOfficeEmailMailboxLoadOptionsCommand : PSCmdlet {
    /// <summary>Bounded policy applied independently to each message.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Options")] public EmailLoadOptions? MessageOptions { get; set; }
    /// <summary>Escaping convention to decode.</summary>
    [Parameter] public MboxVariant Variant { get; set; } = MboxVariant.Auto;
    /// <summary>Maximum messages in one mailbox.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxMessageCount { get; set; } = 100000;
    /// <summary>Maximum aggregate source bytes consumed from one mailbox.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long MaxInputBytes { get; set; } = 512L * 1024L * 1024L;

    /// <inheritdoc />
    protected override void ProcessRecord() => WriteObject(new EmailMailboxLoadOptions {
        MaxInputBytes = MaxInputBytes,
        MessageOptions = MessageOptions ?? new EmailLoadOptions(),
        Variant = Variant,
        MaxMessageCount = MaxMessageCount
    });
}
