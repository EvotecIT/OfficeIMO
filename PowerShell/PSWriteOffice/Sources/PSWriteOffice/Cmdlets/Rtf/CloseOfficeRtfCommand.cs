using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;
using OfficeIMO.Rtf;
namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Releases an RtfDocument without saving.</summary>
/// <example><summary>Close a live RTF document without saving it.</summary><code>Close-OfficeRtf -Document $rtf.Document</code></example>
/// <example>
///   <summary>Read a document and discard it.</summary>
///   <code>$rtf = Open-OfficeRtf -Path .\Contracts\Lease.rtf
/// "Paragraphs: $($rtf.Document.Paragraphs.Count)"
/// Close-OfficeRtf -Document $rtf.Document</code>
///   <para>Counts the paragraphs of a contract and releases the document.</para>
/// </example>
[Cmdlet("Close", "OfficeRtf", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficeRtfCommand : OfficeCmdlet {
    /// <summary>Live RTF document to close.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public RtfDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document.Dispose();
    }
}
