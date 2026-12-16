using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Cmdlets.Imaging;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Creates discoverable slide rendering settings for Export-OfficeDocumentImage.</summary>
/// <para>Pass the result to Export-OfficeDocumentImage or ConvertTo-OfficeDocumentImage -Options when rendering slides.</para>
/// <example><summary>Render selected slides without pictures.</summary>
/// <code>$options = New-OfficePowerPointImageExportOptions -Content Background, AutoShapes, SmartArt, TextBoxes, Tables, Charts
/// Export-OfficeDocumentImage -Path ./Deck.pptx -Page 1,3 -OutputDirectory ./Slides -Options $options</code></example>
/// <example><summary>Include hidden slides and shapes.</summary>
/// <code>$options = New-OfficePowerPointImageExportOptions -Content All
/// Export-OfficeDocumentImage -Path ./Deck.pptx -OutputDirectory ./Slides -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficePowerPointImageExportOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PowerPointImageExportOptions))]
public sealed class NewOfficePowerPointImageExportOptionsCommand : OfficeImageOptionsCommandBase<PowerPointImageExportOptions> {
    /// <summary>Slide parts to draw. Defaults to Visible (background and every shape kind); add HiddenShapes or HiddenSlides, or use All.</summary>
    [Parameter(ParameterSetName = "Default")] public PowerPointSlideImageContent Content { get; set; }
    /// <summary>Chart handling: Strict (default) skips charts with formatting that cannot be drawn exactly; BestEffort draws the closest approximation and reports chart-approximation warnings.</summary>
    [Parameter] public OfficeChartFidelity? ChartFidelity { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new PowerPointImageExportOptions();
        ApplyCommon(options);
        if (IsBound(nameof(Content))) options.Content = Content;
        if (ChartFidelity.HasValue) options.ChartRendering.Fidelity = ChartFidelity.Value;
        WriteObject(options);
    }
}
