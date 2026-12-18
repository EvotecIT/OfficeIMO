using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets endnotes of a document or section.</summary>
/// <example>
///   <summary>List endnotes</summary>
///   <code>Get-OfficeWordEndnote -Path .\Policies\Remote-Access.docx</code>
///   <para>Returns the endnotes of the document.</para>
/// </example>
/// <example>
///   <summary>Review policy references</summary>
///   <code>Get-ChildItem -Path .\Policies -Filter *.docx |
///     Get-OfficeWordEndnote |
///     Select-Object -Property ReferenceId, Text</code>
///   <para>Lists the endnote text of every policy in a folder to check the cited standards.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordEndnote", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordNoteInfo))]
public sealed class GetOfficeWordEndnoteCommand : PSCmdlet {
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
        if (ParameterSetName == "Section") { WriteObject(Section!.Endnotes.Select(ToInfo), true); return; }
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) => WriteObject(document.Sections.SelectMany(section => section.Endnotes).Select(ToInfo), true);
    private static WordNoteInfo ToInfo(WordEndnote note) {
        return new WordNoteInfo("Endnote", note.ReferenceId,
            string.Concat(note.Paragraph.GetRuns().Select(run => run.Text)),
            note.TextParagraphs ?? Array.Empty<string>());
    }
}
