using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets bookmarks, optionally by name (wildcards).</summary>
/// <example>
///   <summary>List bookmarks</summary>
///   <code>Get-OfficeWordBookmark -Path .\Reports\Infrastructure-Review.docx</code>
///   <para>Returns every bookmark in the document.</para>
/// </example>
/// <example>
///   <summary>Check that appendix bookmarks exist</summary>
///   <code>$bookmarks = Get-OfficeWordBookmark -Path .\Reports\Infrastructure-Review.docx -Name 'Appendix*'
/// if (-not $bookmarks) {
///     Write-Warning 'The review has no appendix bookmarks.'
/// }</code>
///   <para>Looks up bookmarks by wildcard before a script links to them.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordBookmark", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordBookmark))]
public sealed class GetOfficeWordBookmarkCommand : PSCmdlet {
    /// <summary>Word document paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Bookmark name filter; wildcards are supported.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public string[]? Name { get; set; }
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
        var names = WordFilterHelpers.BuildPatterns(Name);
        WriteObject(document.Bookmarks.Where(item => WordFilterHelpers.Matches(item.Name, names)), true);
    }
}
