using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.PowerPoint.OpenDocument;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Creates ODP to PowerPoint conversion settings.</summary>
/// <example><summary>Omit speaker notes from the converted presentation.</summary>
/// <code>$options = New-OfficeOdpPowerPointOptions -NoSpeakerNotes
/// Convert-OfficeDocument -Path ./Review.odp -OutputPath ./Review.pptx -Options $options</code></example>
/// <example>
///   <summary>Import decks only when nothing is lost.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeOdpPowerPointOptions -FailOnLoss
/// Get-ChildItem -Path .\Archive\2025 -Filter *.odp | Convert-OfficeDocument -To Pptx -OutputDirectory .\Decks -Options $options</code>
///   <para>Converts a folder of ODP decks to PowerPoint and stops on any deck whose conversion would drop content.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeOdpPowerPointOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OdpPowerPointExportOptions))]
public sealed class NewOfficeOdpPowerPointOptionsCommand : OfficeCmdlet {
    /// <summary>Fail the conversion when the target cannot carry all of the source. Without it the loss is reported.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter FailOnLoss { get; set; }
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
        if (FailOnLoss.IsPresent) options.LossPolicy = OfficeLossPolicy.Fail;
        if (MaxTableRows.HasValue) options.MaxTableRows = MaxTableRows.Value;
        if (MaxTableColumns.HasValue) options.MaxTableColumns = MaxTableColumns.Value;
        WriteObject(options);
    }
}
