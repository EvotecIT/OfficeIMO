using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets images from a document, section or paragraph.</summary>
/// <example>
///   <summary>List the images in a document</summary>
///   <code>Get-OfficeWordImage -Path .\Guides\New-Laptop-Setup.docx</code>
///   <para>Returns every image with its size and description.</para>
/// </example>
/// <example>
///   <summary>Audit alternative text across guides</summary>
///   <code>foreach ($file in Get-ChildItem -Path .\Guides -Filter *.docx) {
///     Get-OfficeWordImage -LiteralPath $file.FullName |
///         Where-Object { -not $_.Description } |
///         Select-Object -Property @{ Name = 'Document'; Expression = { $file.Name } }, FileName
/// }</code>
///   <para>Lists images without a description in every guide, so they can be fixed before publishing.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordImage", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordImage))]
public sealed class GetOfficeWordImageCommand : PSCmdlet {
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
    /// <summary>Limits the results to this section.</summary>
    [Parameter(ParameterSetName = "Section", Mandatory = true, ValueFromPipeline = true)]
    public WordSection? Section { get; set; }
    /// <summary>Limits the results to this paragraph.</summary>
    [Parameter(ParameterSetName = "Paragraph", Mandatory = true, ValueFromPipeline = true)]
    public WordParagraph? Paragraph { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Section") { Emit(Section!.Images); return; }
        if (ParameterSetName == "Paragraph") { if (Paragraph!.Image != null) Emit(new[] { Paragraph.Image }); return; }
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) => Emit(document.Images);
    private void Emit(IEnumerable<WordImage> items) => WriteObject(items, true);
}
