using System.Management.Automation;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Closes an email message without saving it, deleting any temporary attachment files it holds.</summary>
/// <example>
///   <summary>Close a message after reading it.</summary>
///   <code>$message | Close-OfficeEmail</code>
/// </example>
/// <example>
///   <summary>Close the file even if inspection fails.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$message = Open-OfficeEmail -Path ./Update.eml
/// try { $message.Subject } finally { Close-OfficeEmail -Document $message }</code>
///   <para>Releases the open file in the finally block.</para>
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
