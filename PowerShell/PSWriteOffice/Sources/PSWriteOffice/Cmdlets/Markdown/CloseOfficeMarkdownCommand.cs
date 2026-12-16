using System.Management.Automation;
using OfficeIMO.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Completes a live Markdown document's lifetime without saving.</summary>
/// <example><summary>Discard pending changes.</summary>
/// <code>$document | Close-OfficeMarkdown</code></example>
/// <example>
///   <summary>Inspect a runbook and discard it.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeMarkdown -Path .\Docs\Runbook.md
/// Get-OfficeMarkdownHeading -Document $doc -MaxLevel 2 | Select-Object Level, Text
/// Close-OfficeMarkdown -Document $doc</code>
///   <para>Opens a runbook, lists its top-level sections and closes it without writing changes.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeMarkdown", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficeMarkdownCommand : PSCmdlet {
    /// <summary>Markdown document to close.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public MarkdownDocument Document { get; set; } = null!;
    /// <inheritdoc />
    protected override void ProcessRecord() => Document.Dispose();
}
