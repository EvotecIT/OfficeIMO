using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates an email message, or builds one in a content block and saves it.</summary>
/// <para>Without a content block the new message is returned. With one, the message is available as $_ and is saved to Path when the block completes; the extension selects EML, EMLX, MSG, OFT or TNEF.</para>
/// <example>
///   <summary>Write a plain-text notice.</summary>
///   <code>New-OfficeEmail -Path .\Notice.eml {
///     $_.Subject = 'Maintenance on Saturday'
///     $_.Body.Text = 'The file servers restart at 22:00.'
/// }</code>
/// </example>
/// <example>
///   <summary>Save a draft message.</summary>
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
public sealed class NewOfficeEmailCommand : OfficeNewLifecycleCmdlet<EmailDocument> {
    /// <summary>Replace an existing file at Path.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <summary>Save options for the content block, or a hashtable of their properties. -AllowLoss overrides their loss policy.</summary>
    [Parameter(ParameterSetName = "Content"), OfficeOptionsTransformation(typeof(EmailSaveOptions)), ValidateNotNull]
    public EmailSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        RunDocument(Path, true, Force, path => path == null ? EmailDocument.Create() : EmailDocument.Create(path),
            (document, path, _) => {
                var options = SaveOptions?.Clone() ?? new EmailSaveOptions();
                OfficeSwitch.ApplyLossPolicy(MyInvocation.BoundParameters, options);
                return document.Save(path, options);
            }, saveOptions: SaveOptions, saveRefusesLoss: true);
    }

    /// <inheritdoc />
    protected override void InvokeContent(EmailDocument document) =>
        Content!.InvokeWithContext(null, new List<PSVariable> { new PSVariable("_", document) });
}
