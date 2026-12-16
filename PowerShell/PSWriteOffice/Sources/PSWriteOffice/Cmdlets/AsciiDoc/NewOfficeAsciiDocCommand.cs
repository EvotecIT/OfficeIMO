using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.AsciiDoc;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.AsciiDoc;

/// <summary>Creates a live AsciiDoc document, or saves the document a content block builds.</summary>
/// <para>Inside the block, Add-OfficeAsciiDocHeading and Add-OfficeAsciiDocParagraph use the new document without -Document.</para>
/// <example><summary>Write a document in one block.</summary>
/// <code>New-OfficeAsciiDoc -Path ./notes.adoc {
///     AsciiDocHeading 'Release notes'
///     AsciiDocParagraph 'The *importer* keeps source formatting.'
/// }</code></example>
/// <example><summary>Compose a live document and save it later.</summary>
/// <code>$document = New-OfficeAsciiDoc -Path ./notes.adoc
/// $document | Add-OfficeAsciiDocParagraph -Text 'Draft'
/// $document | Save-OfficeAsciiDoc
/// $document | Close-OfficeAsciiDoc</code></example>
[Cmdlet(VerbsCommon.New, "OfficeAsciiDoc", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(AsciiDocDocument), typeof(FileInfo))]
public sealed class NewOfficeAsciiDocCommand : OfficeNewLifecycleCmdlet<AsciiDocDocument> {
    /// <summary>Replace an existing file. A failed block leaves it unchanged.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <summary>Save options for the content block, or a hashtable of their properties.</summary>
    [Parameter(ParameterSetName = "Content"), OfficeOptionsTransformation(typeof(AsciiDocSaveOptions)), ValidateNotNull]
    public AsciiDocSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        RunDocument(Path, isNew: true, Force.IsPresent,
            path => path == null ? AsciiDocDocument.Create() : AsciiDocDocument.Create(path),
            (document, path, allowLoss) => document.Save(path, AsciiDocCommandOptions.Save(SaveOptions, allowLoss)),
            saveOptions: SaveOptions);
    }
}

/// <summary>Builds the save options the AsciiDoc lifecycle commands pass to the engine.</summary>
internal static class AsciiDocCommandOptions {
    internal static AsciiDocSaveOptions Save(AsciiDocSaveOptions? supplied, bool allowLoss) {
        AsciiDocSaveOptions options = supplied?.Clone() ?? new AsciiDocSaveOptions { Mode = AsciiDocWriterMode.Preserve, NewLine = null };
        if (supplied == null || allowLoss) options.LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        return options;
    }
}
