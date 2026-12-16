using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown block quote.</summary>
/// <example>
///   <summary>Add an executive takeaway quote.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\ExecutiveSummary.md {
///     Add-OfficeMarkdownHeading -Level 1 -Text 'Executive summary'
///     Add-OfficeMarkdownQuote -Text 'The release is ready when examples, generated docs, and artifact readback all agree.'
///     Add-OfficeMarkdownParagraph -Text 'Detailed validation follows.'
/// }</code>
///   <para>Appends a quote block to the current Markdown document.</para>
/// </example>
/// <example>
///   <summary>Quote the best survey comments.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$comments = Import-OfficeCsv -Path .\Data\Survey.csv | Where-Object { [int]$_.Score -ge 9 } | Select-Object -First 3
/// New-OfficeMarkdown -Path .\Reports\Customer-Voice.md {
///     MarkdownHeading 'What customers said'
///     foreach ($comment in $comments) {
///         MarkdownQuote "$($comment.Comment) ($($comment.Company))"
///     }
/// }</code>
///   <para>Adds the top three comments from a customer survey as quotes.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownQuote", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownQuote") ]
public sealed class AddOfficeMarkdownQuoteCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Quote text.</summary>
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
        doc.AddQuote(Text ?? string.Empty);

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
