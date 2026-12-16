using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds a named bookmark at the current generated PDF flow position.</summary>
/// <example>
///   <summary>Add a bookmark target and link to it.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\Examples\Documents\PdfBookmarks.pdf {
///     Add-OfficePdfText -Text 'Jump to details' -LinkBookmark 'details' -Color '#2563EB' -Underline Single
///     Add-OfficePdfPageBreak
///     Add-OfficePdfBookmark -Name 'details'
///     Add-OfficePdfHeading -Text 'Details' -Level 2
///   }</code>
///   <para>Creates an internal link target inside the generated PDF.</para>
/// </example>
/// <example>
///   <summary>Link a contents list to sections.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$sections = 'Scope', 'Findings', 'Recommendations'
/// New-OfficePdf -Path .\Audit\Security-Audit.pdf {
///     PdfHeading 'Security audit 2026'
///     PdfList {
///         foreach ($section in $sections) {
///             PdfListItem {
///                 PdfText $section -LinkBookmark $section.ToLower()
///             }
///         }
///     }
///     foreach ($section in $sections) {
///         PdfPageBreak
///         PdfBookmark $section.ToLower()
///         PdfHeading $section
///     }
/// }</code>
///   <para>Builds a small contents list whose entries jump to bookmarks placed before each section.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePdfBookmark", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(PdfDocument))]
[Alias("PdfBookmark") ]
public sealed class AddOfficePdfBookmarkCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>PDF document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public PdfDocument Document { get; set; } = null!;

    /// <summary>Bookmark name.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Name { get; set; } = string.Empty;

    /// <summary>Emit the updated document.</summary>
    [Parameter(ParameterSetName = ParameterSetDocument)]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var document = PdfCommandUtilities.ComposeContent(this, Document, ParameterSetName, ParameterSetDocument,
            content => content.Bookmark(Name));
        if (PassThru.IsPresent && document != null)
        {
            WriteObject(document);
        }
    }
}
