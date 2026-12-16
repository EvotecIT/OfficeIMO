using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word.Markdown;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Creates native Word-to-Markdown options for Convert-OfficeDocument.</summary>
/// <example><summary>Retain underline and highlight markup in a runbook.</summary>
/// <code>$options = New-OfficeWordMarkdownOptions -IncludeUnderline -IncludeHighlight
/// Convert-OfficeDocument -Path ./Runbook.docx -To Markdown -OutputPath ./Runbook.md -Options $options</code></example>
/// <example>
///   <summary>Move runbooks into a Git repository.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeWordMarkdownOptions -ImageExportMode Files -ImageDirectory .\docs\images
/// Get-ChildItem -Path .\Runbooks -Filter *.docx |
///     Convert-OfficeDocument -To Markdown -OutputDirectory .\docs -Options $options</code>
///   <para>Converts each runbook to Markdown and writes its images as files next to the pages.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeWordMarkdownOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordMarkdownExportOptions))]
public sealed class NewOfficeWordMarkdownOptionsCommand : OfficeCmdlet {
    /// <summary>Font family whose runs become inline code; omission uses the native monospace resolver.</summary>
    [Parameter(ParameterSetName = "Default"), ValidateNotNullOrEmpty]
    public string? Font { get; set; }

    /// <summary>Wrap underlined text in HTML underline tags.</summary>
    [Parameter]
    public SwitchParameter IncludeUnderline { get; set; }

    /// <summary>Wrap highlighted text in double equals signs.</summary>
    [Parameter]
    public SwitchParameter IncludeHighlight { get; set; }

    /// <summary>How images are written: Embedded data URIs, Files that the Markdown links, or Auto, the default, which writes files beside a saved Markdown file.</summary>
    [Parameter]
    public OfficeImageExportMode ImageExportMode { get; set; }

    /// <summary>Filesystem folder for images written as files; this command does not create it.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ImageDirectory { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new WordMarkdownExportOptions();
        if (Font != null) options.CodeFontFamily = Font;
        if (BoundSwitch(nameof(IncludeUnderline)) is bool underline) options.IncludeUnderline = underline;
        if (BoundSwitch(nameof(IncludeHighlight)) is bool highlight) options.IncludeHighlight = highlight;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(ImageExportMode))) options.ImageExportMode = ImageExportMode;
        if (ImageDirectory != null) options.ImageDirectory = ResolveOutputDirectory(ImageDirectory);
        WriteObject(options);
    }
}
