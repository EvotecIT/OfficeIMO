using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word;
using PSWriteOffice.Cmdlets.Imaging;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Creates discoverable page and rendering settings for Export-OfficeDocumentImage when it renders Word documents.</summary>
/// <example><summary>Render two pages with bounded raster output.</summary>
/// <code>$options = New-OfficeWordImageExportOptions -MaxRasterPixelCount 10000000
/// Export-OfficeDocumentImage -Path ./Report.docx -Page 1-2 -Dpi 144 -OutputDirectory ./Pages -Options $options</code></example>
/// <example>
///   <summary>Make bounded thumbnails for a document library.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeWordImageExportOptions -MaxOutputWidth 800 -RenderTimeoutSeconds 30
/// Get-ChildItem -Path .\Library -Filter *.docx |
///     Export-OfficeDocumentImage -Page 1 -OutputDirectory .\Library\Thumbnails -Options $options</code>
///   <para>Renders capped-size previews of each document with a render timeout, so a bad file cannot stall the batch.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeWordImageExportOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordImageExportOptions))]
public sealed class NewOfficeWordImageExportOptionsCommand : OfficeImageOptionsCommandBase<WordImageExportOptions> {

    /// <summary>Maximum output width in pixels.</summary>
    [Parameter(ParameterSetName = "Default"), ValidateRange(1, int.MaxValue)]
    public override int? MaxOutputWidth { get => base.MaxOutputWidth; set => base.MaxOutputWidth = value; }

    /// <summary>Chart handling: Strict (default) skips charts with formatting that cannot be drawn exactly; BestEffort draws the closest approximation and reports chart-approximation warnings.</summary>
    [Parameter] public OfficeChartFidelity? ChartFidelity { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new WordImageExportOptions();
        ApplyCommon(options);
        if (ChartFidelity.HasValue) options.ChartRendering.Fidelity = ChartFidelity.Value;
        WriteObject(options);
    }
}
