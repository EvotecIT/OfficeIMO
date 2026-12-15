using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word.OpenDocument;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Creates ODT to Word conversion settings.</summary>
/// <example>
///   <summary>Omit images and headers when converting ODT to Word.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeOdtWordOptions -NoImages -NoHeadersAndFooters
/// Convert-OfficeDocument -Path .\Report.odt -OutputPath .\Report.docx -Options $options</code>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeOdtWordOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OdtWordExportOptions))]
public sealed class NewOfficeOdtWordOptionsCommand : PSCmdlet {
    /// <summary>Whether conversion loss is reported or rejected.</summary>
    [Parameter(ParameterSetName = "Default")] public OfficeLossPolicy? LossPolicy { get; set; }
    /// <summary>Omit embedded images.</summary>
    [Parameter] public SwitchParameter NoImages { get; set; }
    /// <summary>Omit default headers and footers.</summary>
    [Parameter] public SwitchParameter NoHeadersAndFooters { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OdtWordExportOptions();
        if (LossPolicy.HasValue) options.LossPolicy = LossPolicy.Value;
        if (IsBound(nameof(NoImages))) options.IncludeImages = !NoImages.IsPresent;
        if (IsBound(nameof(NoHeadersAndFooters))) options.IncludeHeadersAndFooters = !NoHeadersAndFooters.IsPresent;
        WriteObject(options);
    }
    private bool IsBound(string name) => MyInvocation.BoundParameters.ContainsKey(name);
}
