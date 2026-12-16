using System.Management.Automation;
using PSWriteOffice.Foundation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Closes one or more tracked Word documents without saving them.</summary>
/// <para>Releases the native document and writes no output. Save changes explicitly with Save-OfficeWord before closing.</para>
/// <example>
///   <summary>Save and close a document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeWord -Path .\Report.docx
/// Save-OfficeWord -Document $doc -Path .\Report-final.docx
/// Close-OfficeWord -Document $doc</code>
///   <para>Saves updates to <c>Report-final.docx</c>, then releases the document.</para>
/// </example>
/// <example>
///   <summary>Close the most recently tracked document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Close-OfficeWord</code>
///   <para>Closes the current tracked document when a document is not passed explicitly.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeWord", DefaultParameterSetName = ParameterSetDocument)]
[OutputType(typeof(void))]
public sealed class CloseOfficeWordCommand : OfficeCmdlet {
    private const string ParameterSetDocument = "Document";
    private const string ParameterSetAll = "All";

    /// <summary>Word document to close; omission closes the current tracked document.</summary>
    [Parameter(Position = 0, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument), ValidateNotNull]
    public WordDocument? Document { get; set; }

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

        var document = Document ?? WordDocumentService.GetCurrentTrackedDocument();
        if (document == null) {
            throw new PSInvalidOperationException("No tracked Word document was found. Pass -Document or open a document with Open-OfficeWord/New-OfficeWord first.");
        }

        CloseSingleDocument(document);
    }

    private void CloseSingleDocument(WordDocument document) {
        WordDocumentService.EnsureExplicitPersistence(document);
        WordDocumentService.CloseDocument(document);
        OfficeUnsavedNewDocuments.WarnIfUnsaved(this, document, "document", "Word");
    }
}
