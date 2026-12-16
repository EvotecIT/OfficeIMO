using System.Management.Automation;
using OfficeIMO.OpenDocument;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Releases a live OpenDocument document without saving.</summary>
/// <example><summary>Release a document.</summary><code>Close-OfficeOpenDocument -Document $document</code></example>
/// <example>
///   <summary>Inspect a file and close it.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeOpenDocument -Path .\Reports\Budget.ods
/// Get-OfficeDocumentInfo -Document $doc
/// Close-OfficeOpenDocument -Document $doc</code>
///   <para>Reads document information and releases the file without writing.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeOpenDocument", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficeOpenDocumentCommand : PSCmdlet {
    /// <summary>Live document to release.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public OdfDocument Document { get; set; } = null!;
    /// <inheritdoc />
    protected override void ProcessRecord() => Document.Dispose();
}
