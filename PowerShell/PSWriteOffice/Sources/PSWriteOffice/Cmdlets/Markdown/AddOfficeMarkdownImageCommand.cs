using System.Management.Automation;
using OfficeIMO;
using PSWriteOffice.Foundation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown image.</summary>
/// <example>
///   <summary>Add a report image with alt text and sizing.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\Report.md {
///     Add-OfficeMarkdownHeading -Level 2 -Text 'Architecture'
///     Add-OfficeMarkdownImage -Path '.\Assets\architecture.png' -AltText 'Architecture diagram' -Title 'Current architecture' -Width 640px
/// }</code>
///   <para>Appends an image block with accessibility text and optional presentation metadata.</para>
/// </example>
/// <example>
///   <summary>Embed a chart rendered from a workbook.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Export-OfficeDocumentImage -Path .\Reports\Q3-Sales.xlsx -Sheet Summary -Chart Revenue -OutputPath .\Reports\revenue.png
/// New-OfficeMarkdown -Path .\Reports\Q3-Sales.md {
///     MarkdownHeading 'Q3 sales'
///     MarkdownImage .\revenue.png -Alt 'Revenue by region' -Title 'Q3 revenue' -Width 600px
/// }</code>
///   <para>Renders the revenue chart from the Q3 workbook to PNG and references it in the report at 600 pixels wide.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownImage", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownImage") ]
public sealed class AddOfficeMarkdownImageCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Image path or URL.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Path { get; set; } = string.Empty;

    /// <summary>Alternative text for the image.</summary>
    [Parameter]
    public string? AltText { get; set; }

    /// <summary>Optional title for the image.</summary>
    [Parameter]
    public string? Title { get; set; }

    /// <summary>Optional image width; numbers mean points and unit suffixes are accepted.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }

    /// <summary>Optional image height; numbers mean points and unit suffixes are accepted.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        doc.AddImage(Path, AltText, Title, Width, Height);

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
