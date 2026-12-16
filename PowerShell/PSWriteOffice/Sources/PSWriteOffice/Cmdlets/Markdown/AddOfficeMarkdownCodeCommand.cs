using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown code block.</summary>
/// <example>
///   <summary>Add a PowerShell command block to documentation.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$script = @(
///     'Import-Module PSWriteOffice'
///     'Get-OfficeExcelSummary -Path .\report.xlsx'
/// ) -join [Environment]::NewLine
/// New-OfficeMarkdown -Path .\Cookbook.md {
///     Add-OfficeMarkdownHeading -Level 2 -Text 'Workbook summary'
///     Add-OfficeMarkdownCode -Language 'powershell' -Text $script
/// }</code>
///   <para>Appends a fenced code block with a language identifier.</para>
/// </example>
/// <example>
///   <summary>Document a scheduled task.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\Docs\Log-Cleanup.md {
///     MarkdownHeading 'Log cleanup task'
///     MarkdownParagraph 'The scheduled task runs this script every night at 02:00.'
///     MarkdownCode -Language powershell -Text (Get-Content -Path .\Scripts\Remove-OldLogs.ps1 -Raw)
///     MarkdownHeading 'Configuration' -Level 2
///     MarkdownCode -Language json -Text (Get-Content -Path .\Scripts\cleanup.json -Raw)
/// }</code>
///   <para>Embeds the script and its configuration file in a runbook page.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownCode", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownCode") ]
public sealed class AddOfficeMarkdownCodeCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Code language identifier.</summary>
    [Parameter(Position = 0)]
    public string? Language { get; set; }

    /// <summary>Code content.</summary>
    [Parameter(Mandatory = true, Position = 1)]
    public string Text { get; set; } = string.Empty;

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        doc.AddCode(Language ?? string.Empty, Text ?? string.Empty);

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
