using System.Management.Automation;
using OfficeIMO.Epub;
using PSWriteOffice.Services;
using PSWriteOffice.Foundation;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
namespace PSWriteOffice.Cmdlets.Epub;

/// <summary>Adds chapter content, reading order and a navigation entry.</summary>
/// <example>
///   <summary>Adds chapter content, reading order and a navigation entry.</summary>
///   <code>$book | Add-OfficeEpubChapter -Title Opening -Text "Welcome to this handbook."</code>
/// </example>
/// <example>
///   <summary>Add chapters from Markdown files.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeEpub -Path .\Out\Security-Guide.epub -Title 'Security guide' -Author 'Security Office' {
///     foreach ($file in Get-ChildItem -Path .\Book\security -Filter *.md | Sort-Object Name) {
///         $title = (Get-Content -LiteralPath $file.FullName -TotalCount 1).TrimStart('#', ' ')
///         EpubChapter -Title $title -Markdown (Get-Content -LiteralPath $file.FullName -Raw)
///     }
/// }</code>
///   <para>Uses each file's first line as the title and the file as the chapter body.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeEpubChapter", DefaultParameterSetName = "Text")]
[OutputType(typeof(EpubManifestItem))]
[Alias("EpubChapter") ]
public sealed class AddOfficeEpubChapterCommand : OfficeDocumentCmdlet<EpubPublication> {
    /// <summary>Chapter title.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Title { get; set; } = string.Empty;

    /// <summary>Plain text, escaped into XHTML paragraphs.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Text")]
    [AllowEmptyString]
    public string? Text { get; set; }

    /// <summary>Well-formed XHTML body fragment.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Xhtml")]
    public string? Xhtml { get; set; }

    /// <summary>Markdown rendered by the existing Markdown engine. Unsupported raw HTML remains subject to EPUB validation.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Markdown")]
    public string? Markdown { get; set; }

    /// <summary>Optional stable manifest identifier; omission chooses an unused chapter number.</summary>
    [Parameter]
    public string? Id { get; set; }

    /// <summary>Optional package-relative XHTML path.</summary>
    [Parameter]
    public string? ContainerPath { get; set; }

    /// <summary>Return the created or changed object.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        EpubPublication publication = GetDocument();
        string id = Id ?? "chapter-" + (publication.Spine.Count + 1);
        if (Id == null) {
            int suffix = publication.Spine.Count + 1;
            while (publication.Manifest.Any(item => item.Id == id)) id = "chapter-" + (++suffix);
        }
        string body = ParameterSetName == "Xhtml" ? Xhtml!
            : ParameterSetName == "Markdown" ? MarkdownDocument.Parse(Markdown!, new MarkdownLoadOptions { CaptureSyntaxTree = false }).ToHtml()
            : "<p>" + System.Security.SecurityElement.Escape(Text ?? string.Empty)?.Replace("\r\n", "\n").Replace("\n", "</p><p>") + "</p>";
        var chapter = publication.AddChapter(id, ContainerPath ?? "EPUB/text/" + id + ".xhtml", Title, body);
        if (PassThru.IsPresent) WriteObject(chapter);
    }
}
