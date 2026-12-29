using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Adds a bookmark around the content of the current paragraph.</summary>
/// <para>Cross-references to the bookmark show the text that is in the paragraph when the bookmark is added. On an empty paragraph the bookmark marks the position only.</para>
/// <example>
///   <summary>Add a bookmark in a paragraph.</summary>
///   <code>Add-OfficeWordParagraph { Add-OfficeWordText -Text 'Intro'; Add-OfficeWordBookmark -Name 'Intro' }</code>
///   <para>Creates a bookmark named <c>Intro</c> around the text of the paragraph.</para>
/// </example>
/// <example>
///   <summary>Link a summary to bookmarked sections.</summary>
///   <code>$services = 'Email', 'VPN', 'File shares'
///
/// New-OfficeWord -Path .\Reports\Service-Review.docx {
///     WordHeading 'Service review'
///     WordList {
///         foreach ($service in $services) {
///             WordListItem {
///                 WordText $service -LinkBookmark ($service -replace '\s', '')
///             }
///         }
///     }
///     foreach ($service in $services) {
///         WordHeading -Level 2 {
///             WordText $service
///             WordBookmark ($service -replace '\s', '')
///         }
///         WordParagraph "Availability and incidents for $service."
///     }
/// }</code>
///   <para>Bookmarks each service heading and links to it from the summary list.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeWordBookmark", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordBookmark))]
[Alias("WordBookmark") ]
public sealed class AddOfficeWordBookmarkCommand : PSCmdlet
{
    /// <summary>Bookmark name.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Default")]
    public string Name { get; set; } = string.Empty;

    /// <summary>Explicit paragraph to receive the bookmark.</summary>
    [Parameter(ValueFromPipeline = true)]
    public WordParagraph? Paragraph { get; set; }

    /// <summary>Emit the created bookmark.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var paragraph = Paragraph;
        if (paragraph == null)
        {
            var context = WordDslContext.Require(this);
            paragraph = context.CurrentParagraph ?? context.RequireParagraphHost().AddParagraph();
        }

        if (string.IsNullOrWhiteSpace(Name))
        {
            throw new PSArgumentException("Bookmark name cannot be empty.", nameof(Name));
        }

        var bookmark = paragraph.AddBookmark(Name.Trim());

        if (PassThru.IsPresent)
        {
            WriteObject(bookmark);
        }
    }
}
