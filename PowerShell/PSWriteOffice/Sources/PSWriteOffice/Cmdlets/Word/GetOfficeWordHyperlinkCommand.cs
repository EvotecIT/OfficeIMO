using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets hyperlinks, filtered by text, URL or bookmark anchor.</summary>
/// <example>
///   <summary>List the links in a document</summary>
///   <code>Get-OfficeWordHyperlink -Path .\Guides\IT-Handbook.docx</code>
///   <para>Returns every hyperlink with its text and target.</para>
/// </example>
/// <example>
///   <summary>Find links to a retired site</summary>
///   <code>Get-ChildItem -Path .\Guides -Filter *.docx |
///     Get-OfficeWordHyperlink |
///     Where-Object { $_.Uri -and $_.Uri.Host -eq 'intranet.contoso.local' } |
///     Select-Object -Property Text, Uri</code>
///   <para>Lists the links that still point to the old intranet across all guides.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordHyperlink", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordHyperlink))]
public sealed class GetOfficeWordHyperlinkCommand : PSCmdlet {
    /// <summary>Word document paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Display text filter; wildcards are supported.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    [Parameter(ParameterSetName = "Paragraph")]
    public string[]? Text { get; set; }
    /// <summary>Wildcard patterns matched against the hyperlink address.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    [Parameter(ParameterSetName = "Paragraph")]
    public string[]? Uri { get; set; }
    /// <summary>Bookmark anchor filter for internal links; wildcards are supported.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    [Parameter(ParameterSetName = "Paragraph")]
    public string[]? Anchor { get; set; }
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
        if (ParameterSetName == "Section") { Emit(Section!.Hyperlinks); return; }
        if (ParameterSetName == "Paragraph") { if (Paragraph!.Hyperlink != null) Emit(new[] { Paragraph.Hyperlink }); return; }
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) => Emit(document.Hyperlinks);
    private void Emit(IEnumerable<WordHyperlink> items) {
        var text = WordFilterHelpers.BuildPatterns(Text);
        var url = WordFilterHelpers.BuildPatterns(Uri);
        var anchor = WordFilterHelpers.BuildPatterns(Anchor);
        WriteObject(items.Where(item => WordFilterHelpers.Matches(item.Text, text) && WordFilterHelpers.Matches(item.Uri?.ToString(), url) && WordFilterHelpers.Matches(item.Anchor, anchor)), true);
    }
}
