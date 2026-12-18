using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets shapes from a document, section or paragraph.</summary>
/// <example>
///   <summary>List the shapes in a document</summary>
///   <code>Get-OfficeWordShape -Path .\Reports\Service-Health.docx</code>
///   <para>Returns every shape in the report.</para>
/// </example>
/// <example>
///   <summary>Count shapes per section</summary>
///   <code>$doc = Open-OfficeWord -Path .\Reports\Service-Health.docx -ReadOnly
/// $index = 0
/// foreach ($section in Get-OfficeWordSection -Document $doc) {
///     $index++
///     [pscustomobject]@{ Section = $index; Shapes = @(Get-OfficeWordShape -Section $section).Count }
/// }
/// Close-OfficeWord -Document $doc</code>
///   <para>Reads each section of an opened document and reports how many shapes it holds.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordShape", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordShape))]
public sealed class GetOfficeWordShapeCommand : PSCmdlet {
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
        if (ParameterSetName == "Section") { Emit(Section!.Shapes); return; }
        if (ParameterSetName == "Paragraph") { if (Paragraph!.Shape != null) Emit(new[] { Paragraph.Shape }); return; }
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) => Emit(document.Shapes);
    private void Emit(IEnumerable<WordShape> items) => WriteObject(items, true);
}
