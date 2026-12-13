using System.Management.Automation;
using OfficeIMO.Rtf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Saves an RtfDocument to its original path or to a new path.</summary>
/// <remarks>Styles also have their formatting written into the text, so readers without style support show it. The save warns about that when it applies.</remarks>
/// <example><summary>Save a copy of an opened document.</summary><code>Save-OfficeRtf -Document $rtf -Path .\Copy.rtf</code></example>
[Cmdlet(VerbsData.Save, "OfficeRtf", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeRtfCommand : OfficeSaveCmdlet {
    /// <summary>RTF document to save.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public RtfDocument Document { get; set; } = null!;

    /// <summary>Optional destination, which becomes the document's FilePath; omission saves to its FilePath.</summary>
    [Parameter(Position = 0)]
    public string? Path { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string destination = ResolveOutputPath(Path ?? Document.FilePath
            ?? throw new PSArgumentException("Supply Path for a document without an associated destination."));
        SaveDocument(destination, "Save RTF document", () => Document.Save(destination));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
