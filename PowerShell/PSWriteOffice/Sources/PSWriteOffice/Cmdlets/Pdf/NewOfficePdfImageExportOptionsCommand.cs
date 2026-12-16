using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Cmdlets.Imaging;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates discoverable page rendering settings for Export-OfficeDocumentImage.</summary>
/// <para>Pass the result to Export-OfficeDocumentImage or ConvertTo-OfficeDocumentImage -Options when rendering PDF pages.</para>
/// <example>
///   <summary>Create compact PDF thumbnails with bounded output dimensions.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficePdfImageExportOptions -MaxOutputWidth 320 -MaxOutputHeight 320
/// Export-OfficeDocumentImage -Path .\Report.pdf -OutputDirectory .\Thumbnails -Options $options</code>
/// </example>
/// <example>
///   <summary>Render pages as they print.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficePdfImageExportOptions -Target Print
/// Export-OfficeDocumentImage -Path .\Report.pdf -OutputDirectory .\Print -Options $options</code>
///   <para>Uses the print settings: 150 DPI, only annotations marked for printing, and the document's printing permission.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficePdfImageExportOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PdfImageExportOptions))]
public sealed class NewOfficePdfImageExportOptionsCommand : OfficeImageOptionsCommandBase<PdfImageExportOptions> {
    /// <summary>Display (default) renders pages for on-screen viewing; Print uses the print settings and checks the printing permission.</summary>
    [Parameter(ParameterSetName = "Default")] public PdfImageTarget? Target { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = Target == PdfImageTarget.Print ? PdfImageExportOptions.ForPrint() : new PdfImageExportOptions();
        ApplyCommon(options);
        WriteObject(options);
    }
}
