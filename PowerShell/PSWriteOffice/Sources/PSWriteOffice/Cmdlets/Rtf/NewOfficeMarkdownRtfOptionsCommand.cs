using System.Management.Automation;
using OfficeIMO.Rtf.Markdown;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Creates native MarkdownRtfExportOptions settings for document operations.</summary>
/// <example><summary>Create default settings.</summary><code>$options = New-OfficeMarkdownRtfOptions</code></example>
/// <example>
///   <summary>Convert release notes for a ticketing system.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$rtf = New-OfficeMarkdownRtfOptions -PreserveRawHtmlAsText
/// Get-ChildItem .\ReleaseNotes -Filter *.md | Convert-OfficeDocument -To Rtf -OutputDirectory .\ReleaseNotes\Rtf -Options $rtf -NoClobber</code>
///   <para>Converts each Markdown release note to RTF for a help desk that only accepts rich text, without replacing files already there.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeMarkdownRtfOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(OfficeIMO.Rtf.Markdown.MarkdownRtfExportOptions))]
public sealed class NewOfficeMarkdownRtfOptionsCommand : OfficeCmdlet {
    /// <summary>PreserveRawHtmlAsText override; omission preserves the native default.</summary>
    [Parameter(ParameterSetName = "Default")] public SwitchParameter PreserveRawHtmlAsText { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new OfficeIMO.Rtf.Markdown.MarkdownRtfExportOptions();
        if (BoundSwitch(nameof(PreserveRawHtmlAsText)) is bool valuePreserveRawHtmlAsText) options.PreserveRawHtmlAsText = valuePreserveRawHtmlAsText;
        WriteObject(options);
    }
}
