using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets footnotes of a document or section.</summary>
/// <example>
///   <summary>List footnotes</summary>
///   <code>Get-OfficeWordFootnote -Path .\Reports\Q3-Summary.docx</code>
///   <para>Returns the footnotes of the document.</para>
/// </example>
/// <example>
///   <summary>Export footnotes as a source list</summary>
///   <code>Get-OfficeWordFootnote -Path .\Reports\Q3-Summary.docx |
///     Select-Object -Property ReferenceId, Text |
///     Export-Csv -Path .\Reports\Q3-Sources.csv -NoTypeInformation</code>
///   <para>Collects footnote numbers and text into a CSV for the editor.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordFootnote", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordNoteInfo))]
public sealed class GetOfficeWordFootnoteCommand : PSCmdlet {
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

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Section") { WriteObject(Section!.Footnotes.Select(ToInfo), true); return; }
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) => WriteObject(document.Sections.SelectMany(section => section.Footnotes).Select(ToInfo), true);
    private static WordNoteInfo ToInfo(WordFootnote note) {
        return new WordNoteInfo("Footnote", note.ReferenceId,
            string.Concat(note.Paragraph.GetRuns().Select(run => run.Text)),
            note.TextParagraphs ?? Array.Empty<string>());
    }
}
