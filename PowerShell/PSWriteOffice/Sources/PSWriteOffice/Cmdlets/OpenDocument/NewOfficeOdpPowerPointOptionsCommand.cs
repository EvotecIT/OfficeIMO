using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.PowerPoint.OpenDocument;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Creates ODP to PowerPoint conversion settings.</summary>
/// <example><summary>Omit speaker notes from the converted presentation.</summary>
/// <code>$options = New-OfficeOdpPowerPointOptions -NoSpeakerNotes
/// Convert-OfficeDocument -Path ./Review.odp -OutputPath ./Review.pptx -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficeOdpPowerPointOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OdpPowerPointExportOptions))]
public sealed class NewOfficeOdpPowerPointOptionsCommand : OfficeCmdlet {
    /// <summary>Gets or sets whether lost or approximated content is reported (Report, the default) or fails the conversion (Fail).</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeLossPolicy? LossPolicy { get; set; }
    /// <summary>Gets or sets whether embedded images are omitted.</summary>
    [Parameter]
    public SwitchParameter NoImages { get; set; }
    /// <summary>Gets or sets whether speaker notes are omitted.</summary>
    [Parameter]
    public SwitchParameter NoSpeakerNotes { get; set; }
    /// <summary>Gets or sets whether common fill, outline and run formatting is omitted.</summary>
    [Parameter]
    public SwitchParameter NoBasicFormatting { get; set; }
    /// <summary>Gets or sets the maximum number of rows in a converted table.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? MaxTableRows { get; set; }
    /// <summary>Gets or sets the maximum number of columns in a converted table.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? MaxTableColumns { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OdpPowerPointExportOptions {
            IncludeImages = FeatureEnabled("Images"),
            IncludeSpeakerNotes = FeatureEnabled("SpeakerNotes"),
            IncludeBasicFormatting = FeatureEnabled("BasicFormatting")
        };
        if (LossPolicy.HasValue) options.LossPolicy = LossPolicy.Value;
        if (MaxTableRows.HasValue) options.MaxTableRows = MaxTableRows.Value;
        if (MaxTableColumns.HasValue) options.MaxTableColumns = MaxTableColumns.Value;
        WriteObject(options);
    }
}
