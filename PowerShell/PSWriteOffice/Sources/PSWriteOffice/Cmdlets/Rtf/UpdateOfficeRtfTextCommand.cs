using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Rtf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Replaces visible text in RTF documents and returns how many matches were replaced.</summary>
/// <para>The pattern is a regular expression unless -SimpleMatch is used; the replacement may refer to captured groups such as $1.
/// Matching ignores case unless -CaseSensitive is used, and a match does not span paragraphs.
/// A file given by -Path is edited in place and keeps the RTF it does not change, including content the document model does not represent.</para>
/// <example>
///   <summary>Replace a word in an RTF file.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Update-OfficeRtfText -Path .\Status.rtf -Pattern Draft -Replacement Final -SimpleMatch</code>
/// </example>
/// <example>
///   <summary>Reformat ticket numbers in a document that is being edited.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Open-OfficeRtf -Path .\Notes.rtf {
///     Update-OfficeRtfText -Pattern 'TICKET-(\d+)' -Replacement '#$1' -CaseSensitive
/// }</code>
/// </example>
[Cmdlet(VerbsData.Update, "OfficeRtfText", SupportsShouldProcess = true, DefaultParameterSetName = "Context")]
[OutputType(typeof(int))]
public sealed class UpdateOfficeRtfTextCommand : OfficeCmdlet {
    /// <summary>RTF document to change. Omission uses the document of the enclosing New-OfficeRtf or Open-OfficeRtf block.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public RtfDocument? Document { get; set; }

    /// <summary>RTF files to edit in place, with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Literal RTF files to edit in place; accepts FileInfo.FullName and provider PSPath from the pipeline.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Regular expression to find, or literal text with -SimpleMatch.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Pattern { get; set; } = string.Empty;

    /// <summary>Replacement text. Without -SimpleMatch it may refer to captured groups, such as $1.</summary>
    [Parameter(Mandatory = true, Position = 1), AllowEmptyString]
    public string Replacement { get; set; } = string.Empty;

    /// <summary>Match the pattern as literal text instead of a regular expression.</summary>
    [Parameter]
    public SwitchParameter SimpleMatch { get; set; }

    /// <summary>Match case. Without it, matching ignores case.</summary>
    [Parameter]
    public SwitchParameter CaseSensitive { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OfficeTextSearchOptions {
            MatchCase = CaseSensitive.IsPresent,
            MatchMode = SimpleMatch.IsPresent ? OfficeTextMatchMode.Literal : OfficeTextMatchMode.RegularExpression
        };
        if (ParameterSetName is "Path" or "LiteralPath") {
            bool literal = ParameterSetName == "LiteralPath";
            foreach (string input in OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal)) {
                if (!ShouldProcess(input, "Replace text in RTF file")) continue;
                try {
                    RtfLosslessEditor editor = RtfDocument.Load(input).EditLossless();
                    int count = editor.ReplaceAll(Pattern, Replacement, options);
                    if (count > 0) editor.Save(input);
                    WriteObject(count);
                } catch (Exception error) when (error is not (PipelineStoppedException or ActionPreferenceStopException)) {
                    ItemError(error, "rtf-update-failed", input);
                }
            }
            return;
        }
        RtfDocument document = ResolveDocument(Document);
        if (!ShouldProcess(document.FilePath ?? "RTF document", "Replace text")) return;
        WriteObject(document.ReplaceAll(Pattern, Replacement, options));
    }
}
