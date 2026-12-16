using System.Management.Automation;
using OfficeIMO.OpenDocument;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Saves a native OpenDocument model with entry-level preservation diagnostics.</summary>
/// <example><summary>Save a live document to its associated destination.</summary>
/// <code>$document = New-OfficeOpenDocument -Path ./Proposal.odt
/// Save-OfficeOpenDocument -Document $document</code></example>
/// <example>
///   <summary>Save an archive copy and check for loss.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeOpenDocument -Path .\Reports\Budget.ods
/// Save-OfficeOpenDocument -Document $doc -Path .\Archive\Budget-2026.ods -PassThru -ReportVariable report
/// Close-OfficeOpenDocument -Document $doc</code>
///   <para>Fails if any content cannot be written and returns the save result.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeOpenDocument", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeOpenDocumentCommand : OfficeSaveCmdlet {
    /// <summary>OpenDocument model to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public OdfDocument Document { get; set; } = null!;

    /// <summary>Destination path; defaults to the document's associated save path.</summary>
    [Parameter(Position = 0), ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Optional package save and preservation settings.</summary>
    [Parameter]
    public OdfSaveOptions? SaveOptions { get; set; }

    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string? destination = Path ?? Document.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) {
            InvalidArgument(new PSArgumentException("Supply Path when the document has no associated destination."), Document);
            return;
        }
        destination = ResolveOutputPath(destination!);
        OpenDocumentCommandUtilities.ValidateOpenDocumentExtension(destination, Document.Kind, nameof(Path));
        OdfSaveOptions options = SaveOptions?.Clone() ?? new OdfSaveOptions();
        ApplySavePolicies(options, SaveOptions);
        SaveDocument(destination, "Save OpenDocument package", () => Document.Save(destination, options));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
