using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown paragraph.</summary>
/// <example>
///   <summary>Add narrative text between generated sections.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\Report.md {
///     Add-OfficeMarkdownHeading -Level 1 -Text 'Operational Report'
///     Add-OfficeMarkdownParagraph -Text 'This report is generated automatically from validated source data.'
///     Add-OfficeMarkdownParagraph -Text 'Use the linked artifacts for workbook, PDF, and presentation proof.'
/// }</code>
///   <para>Appends paragraph text to the current Markdown document.</para>
/// </example>
/// <example>
///   <summary>Mix bold text and a link in one paragraph.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\Reports\Backup-Status.md {
///     MarkdownHeading 'Backup status'
///     MarkdownParagraph {
///         MarkdownText 'Overall: ' -Bold
///         MarkdownText 'healthy. Details are on the '
///         MarkdownText 'backup dashboard' -Link 'https://status.example.com/backups'
///         MarkdownText '.'
///     }
/// }</code>
///   <para>Builds the paragraph from MarkdownText runs so part of it is bold and part is a link.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownParagraph", DefaultParameterSetName = "Text")]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownParagraph") ]
public sealed class AddOfficeMarkdownParagraphCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "DocumentText")]
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "DocumentContent")]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Paragraph text.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Text")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "DocumentText"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;

    /// <summary>Rich text composed with MarkdownText children.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Content")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "DocumentContent")]
    public ScriptBlock? Content { get; set; }

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        if (Content == null) doc.AddParagraph(Text);
        else doc.AddParagraph(inline => { using (OfficeDocumentContext.Push(inline)) Content.InvokeReturnAsIs(); });

        if (PassThru.IsPresent)
        {
            created!.Write(this, doc);
        }
    }

    private MarkdownDocument ResolveDocument()
    {
        if (ParameterSetName.StartsWith("Document", System.StringComparison.Ordinal))
        {
            return Document ?? throw new PSArgumentException("Provide a Markdown document.");
        }

        return MarkdownDslContext.Require(this).Document;
    }
}
