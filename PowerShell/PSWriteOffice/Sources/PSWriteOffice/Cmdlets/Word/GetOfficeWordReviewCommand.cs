using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Reports comments, threads, tracked revisions and unsupported review metadata.</summary>
/// <example>
///   <summary>Report comments and tracked changes</summary>
///   <code>Get-OfficeWordReview -Path .\Drafts\Remote-Access-Policy.docx</code>
///   <para>Returns the comments, threads and revisions of a draft without changing it.</para>
/// </example>
/// <example>
///   <summary>Summarize review activity by author</summary>
///   <code>$review = Get-OfficeWordReview -Path .\Drafts\Remote-Access-Policy.docx
/// $review.Revisions |
///     Group-Object -Property Author |
///     Sort-Object -Property Count -Descending |
///     Select-Object -Property Name, Count</code>
///   <para>Counts the tracked revisions per reviewer before the policy goes to sign-off.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordReview", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordReviewReport))]
public sealed class GetOfficeWordReviewCommand : PSCmdlet {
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

    private void Inspect(WordDocument document) => WriteObject(document.InspectReview());
}
