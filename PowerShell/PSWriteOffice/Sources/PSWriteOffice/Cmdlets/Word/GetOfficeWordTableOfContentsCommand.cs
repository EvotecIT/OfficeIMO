using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets the table of contents of a document.</summary>
/// <example>
///   <summary>Get the table of contents</summary>
///   <code>Get-OfficeWordTableOfContents -Path .\Guides\IT-Handbook.docx</code>
///   <para>Returns the table of contents of the document, if it has one.</para>
/// </example>
/// <example>
///   <summary>Add contents only where missing</summary>
///   <code>foreach ($file in Get-ChildItem -Path .\Guides -Filter *.docx) {
///     $doc = Open-OfficeWord -LiteralPath $file.FullName
///     if (Get-OfficeWordTableOfContents -Document $doc) {
///         Update-OfficeWordTableOfContents -Document $doc
///     }
///     Save-OfficeWord -Document $doc
///     Close-OfficeWord -Document $doc
/// }</code>
///   <para>Checks each guide and refreshes the table of contents only in the guides that have one.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordTableOfContents", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordTableOfContents))]
public sealed class GetOfficeWordTableOfContentsCommand : PSCmdlet {
    /// <summary>Word document paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal Word document paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Live Word document; omission uses the enclosing Word content block.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public WordDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) {
        if (document.TableOfContents != null) WriteObject(document.TableOfContents);
    }
}
