using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates an email message, or builds one in a content block and saves it.</summary>
/// <para>Without a content block the new message is returned. With one, the message is available as $_ and is saved to Path when the block completes; the extension selects EML, EMLX, MSG, OFT or TNEF.</para>
/// <example>
///   <summary>Write a plain-text notice.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeEmail -Path .\Notice.eml {
///     $_.Subject = 'Maintenance on Saturday'
///     $_.Body.Text = 'The file servers restart at 22:00.'
/// }</code>
/// </example>
/// <example>
///   <summary>Save a draft message.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$draft = New-OfficeEmail -Path ./Draft.eml
/// try {
///     $draft.Subject = 'Agenda'
///     $draft.Body.Text = 'Review the May forecast.'
///     $draft | Save-OfficeEmail
/// } finally { $draft | Close-OfficeEmail }</code>
///   <para>Saves the message to the path associated with it at creation.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeEmail", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(EmailDocument), typeof(FileInfo))]
public sealed class NewOfficeEmailCommand : OfficeLifecycleCmdlet<EmailDocument> {
    /// <summary>Destination file; required with a content block.</summary>
    [Parameter(Position = 0, ParameterSetName = "Live")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Content")]
    public string? Path { get; set; }

    /// <summary>Block that fills in the message, available as $_. The message is saved when the block completes.</summary>
    [Parameter(Mandatory = true, Position = 1, ParameterSetName = "Content"), ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Accept reductions reported when the message is saved.</summary>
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
        RunDocument(Path, true, Force, path => path == null ? new EmailDocument() : EmailDocument.Create(path),
            (document, path, allowLoss) => document.Save(path, new EmailSaveOptions { LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail }));
    }

    /// <inheritdoc />
    protected override void InvokeContent(EmailDocument document) =>
        Content!.InvokeWithContext(null, new List<PSVariable> { new PSVariable("_", document) });
}
