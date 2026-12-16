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
/// <example>
///   <summary>Import OpenDocument reports only when nothing is lost.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeOdtWordOptions -FailOnLoss
/// Get-ChildItem -Path .\Archive\2025 -Filter *.odt |
///     Convert-OfficeDocument -To Docx -OutputDirectory .\Reports\2025 -Options $options</code>
///   <para>Converts a folder of .odt files to Word and fails a file on any loss.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeOdtWordOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OdtWordExportOptions))]
public sealed class NewOfficeOdtWordOptionsCommand : PSCmdlet {
    /// <summary>Fail the conversion when the target cannot carry all of the source. Without it the loss is reported.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter FailOnLoss { get; set; }
    /// <summary>Omit embedded images.</summary>
    [Parameter] public SwitchParameter NoImages { get; set; }
    /// <summary>Omit default headers and footers.</summary>
    [Parameter] public SwitchParameter NoHeadersAndFooters { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OdtWordExportOptions();
        if (FailOnLoss.IsPresent) options.LossPolicy = OfficeLossPolicy.Fail;
        if (IsBound(nameof(NoImages))) options.IncludeImages = !NoImages.IsPresent;
        if (IsBound(nameof(NoHeadersAndFooters))) options.IncludeHeadersAndFooters = !NoHeadersAndFooters.IsPresent;
        WriteObject(options);
    }
    private bool IsBound(string name) => MyInvocation.BoundParameters.ContainsKey(name);
}
