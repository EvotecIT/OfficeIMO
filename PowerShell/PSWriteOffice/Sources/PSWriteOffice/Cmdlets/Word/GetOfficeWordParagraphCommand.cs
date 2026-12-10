using System.Management.Automation;
using System.Text.RegularExpressions;
using OfficeIMO;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets paragraphs from a document or section, optionally only those matching a pattern, or their text runs.</summary>
/// <example>
/// <summary>List the text runs of a document</summary>
/// <code>Get-OfficeWordParagraph -Path .\Report.docx -Run | Select-Object Text, Bold, Italic</code>
/// <para>Each run is the part of a paragraph that shares one formatting; use $paragraph.GetRuns() for a single paragraph.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordParagraph", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordParagraph), typeof(WordSearchResult))]
public sealed class GetOfficeWordParagraphCommand : PSCmdlet {
    /// <summary>Document paths; supports wildcards.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Optional regular expression, or literal text with SimpleMatch.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public string? Pattern { get; set; }

    /// <summary>Treat Pattern as literal text.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public SwitchParameter SimpleMatch { get; set; }

    /// <summary>Use case-sensitive matching.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public SwitchParameter CaseSensitive { get; set; }

    /// <summary>Emit native grouped match details; requires Pattern.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public SwitchParameter AsResult { get; set; }

    /// <summary>Return the text runs of each selected paragraph instead of the paragraphs.</summary>
    [Parameter]
    public SwitchParameter Run { get; set; }

    /// <summary>Exact document paths, including literal brackets.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Caller-owned document; omission uses the enclosing Word content block.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public WordDocument? Document { get; set; }

    /// <summary>Caller-owned section to inspect.</summary>
    [Parameter(ParameterSetName = "Section", Mandatory = true, ValueFromPipeline = true)]
    public WordSection? Section { get; set; }

    /// <inheritdoc />
    protected override void BeginProcessing() {
        if (Run && AsResult) throw new PSArgumentException("Use either -Run or -AsResult.");
    }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Section") InspectSection(Section!);
        else WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, InspectDocument);
    }

    private void InspectDocument(WordDocument document) {
        if (Pattern == null) {
            if (AsResult) throw new PSArgumentException("-AsResult requires -Pattern.");
            WriteParagraphs(document.Paragraphs);
            return;
        }
        var result = SimpleMatch ? document.Find(Pattern, new OfficeTextSearchOptions { MatchCase = CaseSensitive })
            : document.Find(new Regex(Pattern, CaseSensitive ? RegexOptions.None : RegexOptions.IgnoreCase, TimeSpan.FromSeconds(2)));
        if (AsResult) WriteObject(result);
        else WriteParagraphs(result.Paragraphs);
    }

    private void InspectSection(WordSection section) {
        if (Pattern == null) {
            if (AsResult) throw new PSArgumentException("-AsResult requires -Pattern.");
            WriteParagraphs(section.Paragraphs);
            return;
        }
        var result = SimpleMatch ? section.Find(Pattern, new OfficeTextSearchOptions { MatchCase = CaseSensitive })
            : section.Find(new Regex(Pattern, CaseSensitive ? RegexOptions.None : RegexOptions.IgnoreCase, TimeSpan.FromSeconds(2)));
        if (AsResult) WriteObject(result);
        else WriteParagraphs(result.Paragraphs);
    }

    private void WriteParagraphs(IEnumerable<WordParagraph> paragraphs) {
        if (!Run) { WriteObject(paragraphs, true); return; }
        foreach (var paragraph in paragraphs) WriteObject(paragraph.GetRuns(), true);
    }
}
