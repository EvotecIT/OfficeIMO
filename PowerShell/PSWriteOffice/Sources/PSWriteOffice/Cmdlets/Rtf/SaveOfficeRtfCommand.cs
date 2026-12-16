using System.Management.Automation;
using OfficeIMO.Rtf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Saves an RtfDocument to its original path or to a new path.</summary>
/// <remarks>Unlike the other Save-Office commands, this one saves even when something in the original file can't be kept, and names it in a warning.</remarks>
/// <example><summary>Save a copy of an opened document.</summary><code>Save-OfficeRtf -Document $rtf -Path .\Copy.rtf</code></example>
/// <example>
///   <summary>Normalize RTF exported by an old application.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-ChildItem -Path .\Export -Filter *.rtf | ForEach-Object {
///     $rtf = Open-OfficeRtf -LiteralPath $_.FullName
///     Save-OfficeRtf -Document $rtf.Document -Path (Join-Path .\Archive $_.Name) -PassThru
/// }</code>
///   <para>Reads each exported file and writes a clean copy into the archive folder.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeRtf", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeRtfCommand : OfficeSaveCmdlet {
    /// <summary>RTF document to save.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public RtfDocument Document { get; set; } = null!;

    /// <summary>Optional destination, which becomes the document's FilePath; omission saves to its FilePath.</summary>
    [Parameter(Position = 0)]
    public string? Path { get; set; }

    /// <summary>Save options, or a hashtable of their properties. RTF saves keep going when content can't be kept and name it in a warning, unless the options set LossPolicy to Fail.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(RtfSaveOptions)), ValidateNotNull]
    public RtfSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string destination = ResolveOutputPath(Path ?? Document.FilePath
            ?? throw new PSArgumentException("Supply Path for a document without an associated destination."));
        SaveDocument(destination, "Save RTF document", () => Document.Save(destination, SaveOptions?.Clone()));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
