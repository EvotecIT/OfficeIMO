using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets sections of a document.</summary>
/// <example>
///   <summary>Get the sections of a document</summary>
///   <code>Get-OfficeWordSection -Path .\Reports\Infrastructure-Review.docx</code>
///   <para>Returns every section with its page layout.</para>
/// </example>
/// <example>
///   <summary>Apply the house margins to every section</summary>
///   <code>$doc = Open-OfficeWord -Path .\Reports\Infrastructure-Review.docx
/// $doc | Get-OfficeWordSection | Set-OfficeWordPageSetup -Margin 2cm -PageSize A4
/// Save-OfficeWord -Document $doc
/// Close-OfficeWord -Document $doc</code>
///   <para>Pipes each section of an opened document into Set-OfficeWordPageSetup and saves.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordSection", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordSection))]
public sealed class GetOfficeWordSectionCommand : PSCmdlet {
    /// <summary>Word document paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Zero-based section indexes to return.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public int[]? Index { get; set; }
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
        IEnumerable<WordSection> sections = document.Sections;
        if (Index != null && Index.Length > 0) {
            var selected = new List<WordSection>();
            foreach (int index in Index) {
                if (index < 1 || index > document.Sections.Count) throw new PSArgumentOutOfRangeException(nameof(Index), index, "Section indices start at one.");
                selected.Add(document.Sections[index - 1]);
            }
            sections = selected;
        }
        WriteObject(sections, true);
    }
}
