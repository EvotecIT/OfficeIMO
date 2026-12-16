using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown heading.</summary>
/// <example>
///   <summary>Add headings that feed the Markdown table of contents.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\Report.md {
///     Add-OfficeMarkdownHeading -Level 1 -Text 'Operational Report'
///     Add-OfficeMarkdownTableOfContents -Title 'Contents' -MinLevel 2 -MaxLevel 3 -Placement Top
///     Add-OfficeMarkdownHeading -Level 2 -Text 'Overview'
///     Add-OfficeMarkdownParagraph -Text 'Current operational state.'
/// }</code>
///   <para>Appends headings that can be included in a generated table of contents.</para>
/// </example>
/// <example>
///   <summary>Group sales by region.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$sales = Import-OfficeCsv -Path .\Data\Sales.csv
/// New-OfficeMarkdown -Path .\Reports\Sales-by-Region.md {
///     MarkdownHeading 'Sales by region'
///     foreach ($region in $sales | Group-Object Region) {
///         MarkdownHeading $region.Name -Level 2
///         MarkdownTable -InputObject $region.Group
///     }
/// }</code>
///   <para>Adds a level-2 heading and a table for every region in the sales export.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownHeading", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownHeading") ]
public sealed class AddOfficeMarkdownHeadingCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Heading level (1-6).</summary>
    [Parameter]
    public int Level { get; set; } = 1;

    /// <summary>Heading text.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Text { get; set; } = string.Empty;

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        if (Level < 1 || Level > 6)
        {
            throw new PSArgumentOutOfRangeException(nameof(Level), Level, "Heading level must be between 1 and 6.");
        }

        doc.AddHeading(Text, Level);

        if (PassThru.IsPresent)
        {
            created!.Write(this, doc);
        }
    }

    private MarkdownDocument ResolveDocument()
    {
        if (ParameterSetName == ParameterSetDocument)
        {
            return Document ?? throw new PSArgumentException("Provide a Markdown document.");
        }

        return MarkdownDslContext.Require(this).Document;
    }
}
