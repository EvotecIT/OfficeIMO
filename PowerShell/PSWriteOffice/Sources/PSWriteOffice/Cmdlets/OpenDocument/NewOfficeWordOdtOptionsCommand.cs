using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word.OpenDocument;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Creates Word to ODT conversion settings.</summary>
/// <example>
///   <summary>Omit images and headers when converting Word to ODT.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeWordOdtOptions -NoImages -NoHeadersAndFooters
/// Convert-OfficeDocument -Path .\Report.docx -OutputPath .\Report.odt -Options $options</code>
/// </example>
/// <example>
///   <summary>Archive reports as OpenDocument.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeWordOdtOptions -FailOnLoss
/// Get-ChildItem -Path .\Reports\2025 -Filter *.docx |
///     Convert-OfficeDocument -To OpenDocument -OutputDirectory .\Archive\2025 -Options $options</code>
///   <para>Converts a folder of reports to .odt and fails a file on any loss, so the records archive only holds faithful copies.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeWordOdtOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordOdtExportOptions))]
public sealed class NewOfficeWordOdtOptionsCommand : PSCmdlet {
    /// <summary>Fail the conversion when the target cannot carry all of the source. Without it the loss is reported.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter FailOnLoss { get; set; }
    /// <summary>Omit embedded images.</summary>
    [Parameter] public SwitchParameter NoImages { get; set; }
    /// <summary>Omit default headers and footers.</summary>
    [Parameter] public SwitchParameter NoHeadersAndFooters { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new WordOdtExportOptions();
        if (FailOnLoss.IsPresent) options.LossPolicy = OfficeLossPolicy.Fail;
        if (IsBound(nameof(NoImages))) options.IncludeImages = !NoImages.IsPresent;
        if (IsBound(nameof(NoHeadersAndFooters))) options.IncludeHeadersAndFooters = !NoHeadersAndFooters.IsPresent;
        WriteObject(options);
    }
    private bool IsBound(string name) => MyInvocation.BoundParameters.ContainsKey(name);
}
