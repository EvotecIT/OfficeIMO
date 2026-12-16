using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown horizontal rule.</summary>
/// <example>
///   <summary>Separate summary and appendix sections.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\Report.md {
///     Add-OfficeMarkdownHeading -Level 2 -Text 'Summary'
///     Add-OfficeMarkdownParagraph -Text 'Key decisions and status.'
///     Add-OfficeMarkdownHorizontalRule
///     Add-OfficeMarkdownHeading -Level 2 -Text 'Appendix'
/// }</code>
///   <para>Appends a horizontal rule between sections of the current Markdown document.</para>
/// </example>
/// <example>
///   <summary>Divide a per-server report.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$servers = Import-OfficeCsv -Path .\Data\Servers.csv
/// New-OfficeMarkdown -Path .\Reports\Servers.md {
///     MarkdownHeading 'Server inventory'
///     foreach ($server in $servers) {
///         MarkdownHeading $server.Name -Level 2
///         MarkdownTable -InputObject $server -View Transpose
///         MarkdownHorizontalRule
///     }
/// }</code>
///   <para>Puts a rule between the sections for each server.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownHorizontalRule", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownHorizontalRule") ]
public sealed class AddOfficeMarkdownHorizontalRuleCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        doc.AddHorizontalRule();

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
