using System.Management.Automation;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Closes an email message without saving it, deleting any temporary attachment files it holds.</summary>
/// <example>
///   <summary>Close a message after reading it.</summary>
///   <code>$message | Close-OfficeEmail</code>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeEmail")]
[OutputType(typeof(void))]
public sealed class CloseOfficeEmailCommand : PSCmdlet {
    /// <summary>Message to close.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true)]
    public EmailDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => Document.Dispose();
}
