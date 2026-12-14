using System.Management.Automation;
using OfficeIMO.Html;
using OfficeIMO.Word.Html;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Creates settings for converting RTF to HTML through the Word document model.</summary>
/// <example><summary>Convert RTF to HTML with paragraph style classes and no built-in stylesheet.</summary>
/// <code>$options = New-OfficeRtfHtmlOptions -IncludeParagraphClasses -DefaultStyles None
/// Convert-OfficeDocument -Path ./Letter.rtf -To Html -OutputPath ./Letter.html -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficeRtfHtmlOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordHtmlExportOptions))]
public sealed class NewOfficeRtfHtmlOptionsCommand : OfficeCmdlet {
    /// <summary>Font family applied to exported text.</summary>
    [Parameter(ParameterSetName = "Default"), ValidateNotNullOrEmpty] public string? Font { get; set; }
    /// <summary>Leave out run font information.</summary>
    [Parameter] public SwitchParameter NoFontStyles { get; set; }
    /// <summary>Leave out list style information.</summary>
    [Parameter] public SwitchParameter NoListStyles { get; set; }
    /// <summary>Write paragraph styles as CSS classes.</summary>
    [Parameter] public SwitchParameter IncludeParagraphClasses { get; set; }
    /// <summary>Write character styles as CSS classes.</summary>
    [Parameter] public SwitchParameter IncludeRunClasses { get; set; }
    /// <summary>How the built-in styles reach the page: Inline, the default, or None. ExternalFile writes them to a .css file named after the HTML file and needs a save straight to a path, so Convert-OfficeDocument rejects it.</summary>
    [Parameter]
    public OfficeHtmlStyleDelivery DefaultStyles { get; set; }
    /// <summary>How images are written: Embedded data URIs, Files that the page links, or Auto, the default, which embeds them.</summary>
    [Parameter] public OfficeImageExportMode ImageExportMode { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new WordHtmlExportOptions {
            IncludeFontStyles = FeatureEnabled("FontStyles"),
            IncludeListStyles = FeatureEnabled("ListStyles"),
            IncludeParagraphClasses = IncludeParagraphClasses.IsPresent,
            IncludeRunClasses = IncludeRunClasses.IsPresent
        };
        if (Font != null) options.FontFamily = Font;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(DefaultStyles))) options.DocumentOutput.DefaultStyles = DefaultStyles;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(ImageExportMode))) options.ImageExportMode = ImageExportMode;
        WriteObject(options);
    }
}
