using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Rtf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Creates an RTF document, live or from a content block that is saved when the block completes.</summary>
/// <example><summary>Write two paragraphs.</summary>
/// <code>New-OfficeRtf -Path .\Note.rtf {
///     RtfParagraph 'Server maintenance starts at 22:00.'
///     RtfParagraph 'Expect a short outage.'
/// }</code></example>
/// <example>
///   <summary>Write styled paragraphs.</summary>
///   <code>New-OfficeRtf -Path .\Notes\Change-Notice.rtf -Content {
///     RtfParagraph 'Change notice' -Bold -Alignment Center
///     RtfParagraph 'The file servers restart on Saturday at 22:00.'
///     RtfParagraph 'Save your work before you leave.' -Italic
/// }</code>
///   <para>A content block of RtfParagraph commands, saved when the block ends.</para>
/// </example>
/// <example><summary>Create a live document and save it later.</summary>
/// <code>$document = New-OfficeRtf -Path .\Draft.rtf
/// Add-OfficeRtfParagraph -Document $document -Text 'Draft'
/// Save-OfficeRtf -Document $document</code></example>
[Cmdlet(VerbsCommon.New, "OfficeRtf", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(RtfDocument), typeof(FileInfo))]
public sealed class NewOfficeRtfCommand : OfficeNewLifecycleCmdlet<RtfDocument> {
    /// <summary>Replace an existing file. A failed block leaves it unchanged.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <summary>Save options for the content block, or a hashtable of their properties. -AllowLoss overrides their loss policy.</summary>
    [Parameter(ParameterSetName = "Content"), OfficeOptionsTransformation(typeof(RtfSaveOptions)), ValidateNotNull]
    public RtfSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        RunDocument(Path, isNew: true, Force.IsPresent,
            path => path == null ? RtfDocument.Create() : RtfDocument.Create(path),
            (document, path, allowLoss) => {
                var options = SaveOptions?.Clone() ?? new RtfSaveOptions();
                options.LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
                return document.Save(path, options);
            }, saveOptions: SaveOptions);
    }

    /// <inheritdoc />
    protected override void InvokeContent(RtfDocument document) {
        using (OfficeDocumentContext.Push(document)) Content!.InvokeReturnAsIs();
    }
}
