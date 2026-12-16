using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Closes a live presentation without saving it.</summary>
/// <para>Releases the native document and writes no output. Save changes explicitly with Save-OfficePowerPoint before closing. Documents configured for SaveOnDispose must be reopened with explicit persistence.</para>
/// <example>
///   <summary>Save and close a deck.</summary>
///   <code>$deck = Open-OfficePowerPoint -Path ./Review.pptx
/// Save-OfficePowerPoint -Document $deck
/// Close-OfficePowerPoint -Document $deck</code>
/// </example>
/// <example>
///   <summary>Always release a deck after reading it.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$deck = Open-OfficePowerPoint -Path .\Reports\Q3-Review.pptx
/// try {
///     Get-OfficePowerPointSlide -Document $deck -Summary | Where-Object { -not $_.HasNotes } | Select-Object SlideIndex, Title
/// } finally {
///     Close-OfficePowerPoint -Document $deck
/// }</code>
///   <para>Reads slide summaries and closes the presentation in a finally block, so the file is released even if the script fails.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficePowerPoint", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficePowerPointCommand : OfficeCmdlet {
    /// <summary>Live presentation to close.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Document"), ValidateNotNull]
    public PowerPointDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        PowerPointDocument document = Document;
        try {
            PowerPointDocumentService.CloseDocument(document, save: false, show: false);
            OfficeUnsavedNewDocuments.WarnIfUnsaved(this, document, "presentation", "PowerPoint");
        }
        catch (PipelineStoppedException) { throw; }
        catch (System.Exception error) { ItemError(error, "document-close-failed", document); }
    }
}
