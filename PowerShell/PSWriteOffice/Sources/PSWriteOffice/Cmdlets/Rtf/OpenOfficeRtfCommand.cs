using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;
using OfficeIMO.Rtf;
namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Reads an RTF file or RTF text into a document that keeps its original source, embedded payloads and diagnostics.</summary>
/// <example><summary>Use the native OfficeRtf command.</summary><code>$rtf = Open-OfficeRtf -Path .\Contract.rtf</code></example>
[Cmdlet("Open", "OfficeRtf", DefaultParameterSetName = "Path")]
[OutputType(typeof(RtfDocument))]
public sealed class OpenOfficeRtfCommand : OfficeCmdlet {
    /// <summary>Path for this operation.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    public string? Path { get; set; }
    /// <summary>LiteralPath for this operation.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string? LiteralPath { get; set; }
    /// <summary>Text for this operation.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true)]
    public string? Text { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Text != null) { WriteObject(RtfDocument.Parse(Text)); return; }
        foreach (var path in OfficePath.ResolveInput(SessionState, LiteralPath ?? Path!, LiteralPath != null)) WriteObject(RtfDocument.Load(path));
    }
}
