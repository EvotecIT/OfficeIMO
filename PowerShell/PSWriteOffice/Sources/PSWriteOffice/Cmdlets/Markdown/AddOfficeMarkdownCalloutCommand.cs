using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown callout block.</summary>
/// <example>
///   <summary>Add release callouts to a Markdown report.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\ReleaseNotes.md {
///     Add-OfficeMarkdownHeading -Level 1 -Text 'Release notes'
///     Add-OfficeMarkdownCallout -Kind 'note' -Title 'Validation' -Text 'Artifacts were generated from deterministic example data.'
///     Add-OfficeMarkdownCallout -Kind 'warning' -Title 'Manual step' -Text 'Open the workbook in desktop Excel before publishing pivots.'
/// }</code>
///   <para>Appends callout blocks while composing a Markdown report.</para>
/// </example>
/// <example>
///   <summary>Warn about expiring certificates.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$expiring = Get-ChildItem -Path Cert:\LocalMachine\My | Where-Object NotAfter -lt (Get-Date).AddDays(30)
/// New-OfficeMarkdown -Path .\Reports\Certificates.md -Force {
///     MarkdownHeading 'Certificate review'
///     if ($expiring) {
///         MarkdownCallout -Kind WARNING -Title 'Renew soon' -Text "$(@($expiring).Count) certificates expire within 30 days."
///         MarkdownTable -InputObject ($expiring | Select-Object Subject, NotAfter, Thumbprint)
///     } else {
///         MarkdownCallout -Kind TIP -Title 'All clear' -Text 'No certificate expires in the next 30 days.'
///     }
/// }</code>
///   <para>Adds a warning and a table when certificates expire within 30 days, otherwise a tip.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownCallout", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownCallout") ]
public sealed class AddOfficeMarkdownCalloutCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Callout kind (e.g. note, tip, warning).</summary>
    [Parameter(Mandatory = true, Position = 0)]
    [ArgumentCompleter(typeof(OfficeMarkdownCalloutKindArgumentCompleter))]
    public string Kind { get; set; } = "note";

    /// <summary>Callout title.</summary>
    [Parameter(Mandatory = true, Position = 1)]
    public string Title { get; set; } = string.Empty;

    /// <summary>Callout body text.</summary>
    [Parameter(Mandatory = true, Position = 2)]
    public string Text { get; set; } = string.Empty;

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        doc.AddCallout(Kind, Title, Text);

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
