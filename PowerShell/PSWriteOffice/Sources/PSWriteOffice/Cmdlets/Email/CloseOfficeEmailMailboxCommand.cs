using System.Management.Automation;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Closes an mbox mailbox without saving it.</summary>
/// <example>
///   <summary>Close a mailbox after reading it.</summary>
///   <code>$mailbox | Close-OfficeEmailMailbox</code>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeEmailMailbox")]
[OutputType(typeof(void))]
public sealed class CloseOfficeEmailMailboxCommand : PSCmdlet {
    /// <summary>Mailbox to close.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true)]
    public EmailMailbox Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => Document.Dispose();
}
