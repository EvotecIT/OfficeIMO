using System.Management.Automation;
using PSWriteOffice.Foundation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Closes one or more tracked Word documents without saving them.</summary>
/// <para>Releases the native document and writes no output. Save changes explicitly with Save-OfficeWord before closing.</para>
/// <example>
///   <summary>Save and close a document.</summary>
///   <code>$doc = Open-OfficeWord -Path .\Report.docx
/// Save-OfficeWord -Document $doc -Path .\Report-final.docx
/// Close-OfficeWord -Document $doc</code>
///   <para>Saves updates to <c>Report-final.docx</c>, then releases the document.</para>
/// </example>
/// <example>
///   <summary>Close everything a script left open.</summary>
///   <code>Close-OfficeWord -All</code>
///   <para>Releases every tracked document in the session without saving.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeWord", DefaultParameterSetName = ParameterSetDocument)]
[OutputType(typeof(void))]
public sealed class CloseOfficeWordCommand : OfficeCmdlet {
    private const string ParameterSetDocument = "Document";
    private const string ParameterSetAll = "All";

    /// <summary>Word document to close.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument), ValidateNotNull]
    public WordDocument Document { get; set; } = null!;

    /// <summary>Close all tracked documents for the current runspace.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetAll)]
    public SwitchParameter All { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (All.IsPresent) {
            var documents = WordDocumentService.GetTrackedDocuments();
            for (var index = documents.Count - 1; index >= 0; index--) {
                CloseSingleDocument(documents[index]);
            }
            return;
        }

        CloseSingleDocument(Document);
    }

    private void CloseSingleDocument(WordDocument document) {
        WordDocumentService.EnsureExplicitPersistence(document);
        WordDocumentService.CloseDocument(document);
        OfficeUnsavedNewDocuments.WarnIfUnsaved(this, document, "document", "Word");
    }
}
