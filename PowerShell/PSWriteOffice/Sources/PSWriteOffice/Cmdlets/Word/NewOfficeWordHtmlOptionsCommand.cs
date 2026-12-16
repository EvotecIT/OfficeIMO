using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Word.Html;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Creates native Word-to-HTML options for Convert-OfficeDocument.</summary>
/// <example><summary>Export reusable paragraph and run style classes.</summary>
/// <code>$options = New-OfficeWordHtmlOptions -IncludeParagraphClasses -IncludeRunClasses
/// Convert-OfficeDocument -Path ./Guide.docx -To Html -OutputPath ./Guide.html -Options $options</code></example>
/// <example>
///   <summary>Publish guides to the intranet.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeWordHtmlOptions -IncludeParagraphClasses -IncludeRunClasses -ImageExportMode Files
/// Get-ChildItem -Path .\Guides -Filter *.docx |
///     Convert-OfficeDocument -To Html -OutputDirectory .\Site\Guides -Options $options</code>
///   <para>Converts each guide to HTML with style classes for the site stylesheet and image files instead of embedded data.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeWordHtmlOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordHtmlExportOptions))]
public sealed class NewOfficeWordHtmlOptionsCommand : OfficeCmdlet {
    /// <summary>Font family applied to exported text.</summary>
    [Parameter(ParameterSetName = "Default"), ValidateNotNullOrEmpty]
    public string? Font { get; set; }

    /// <summary>Leave out run font information.</summary>
    [Parameter]
    public SwitchParameter NoFontStyles { get; set; }

    /// <summary>Leave out list style information.</summary>
    [Parameter]
    public SwitchParameter NoListStyles { get; set; }

    /// <summary>Write paragraph styles as CSS classes.</summary>
    [Parameter]
    public SwitchParameter IncludeParagraphClasses { get; set; }

    /// <summary>Write character styles as CSS classes.</summary>
    [Parameter]
    public SwitchParameter IncludeRunClasses { get; set; }

    /// <summary>Layout style of the built-in stylesheet; WordLike is the default.</summary>
    [Parameter]
    public OfficeHtmlStyle Style { get; set; }

    /// <summary>Colors and fonts that replace those of -Style: a built-in theme name, an OfficeTheme, or a Word, Excel or PowerPoint document or template to take them from.</summary>
    [Parameter, OfficeThemeTransformation]
    public OfficeThemeInput? Theme { get; set; }

    /// <summary>A complete HTML document, the default, or a fragment to place in another page.</summary>
    [Parameter]
    public OfficeHtmlShell Shell { get; set; }

    /// <summary>How the built-in styles reach the page: Inline, the default; Link with -StylesheetHref; ExternalFile, a .css file written next to the HTML file; or None.</summary>
    [Parameter]
    public OfficeHtmlStyleDelivery DefaultStyles { get; set; }

    /// <summary>Address of your own stylesheet, used with -DefaultStyles Link.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? StylesheetHref { get; set; }

    /// <summary>How images are written: Embedded data URIs, Files that the page links, or Auto, the default, which embeds them.</summary>
    [Parameter]
    public OfficeImageExportMode ImageExportMode { get; set; }

    /// <summary>Filesystem folder for images written as files; the default is a folder beside the saved HTML file.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ImageDirectory { get; set; }

    /// <summary>Omit footnotes from the exported HTML.</summary>
    [Parameter]
    public SwitchParameter ExcludeFootnotes { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new WordHtmlExportOptions {
            IncludeFontStyles = FeatureEnabled("FontStyles"),
            IncludeListStyles = FeatureEnabled("ListStyles")
        };
        if (Font != null) options.FontFamily = Font;
        if (BoundSwitch(nameof(IncludeParagraphClasses)) is bool paragraphs) options.IncludeParagraphClasses = paragraphs;
        if (BoundSwitch(nameof(IncludeRunClasses)) is bool runs) options.IncludeRunClasses = runs;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Style))) options.Style = Style;
        if (Theme != null) options.Theme = Theme.Resolve(OfficeTheme.FromDocument);
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Shell))) options.DocumentOutput.Shell = Shell;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(DefaultStyles))) options.DocumentOutput.DefaultStyles = DefaultStyles;
        if (StylesheetHref != null) options.DocumentOutput.StylesheetHref = StylesheetHref;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(ImageExportMode))) options.ImageExportMode = ImageExportMode;
        if (ImageDirectory != null) options.ImageDirectory = ResolveOutputDirectory(ImageDirectory);
        if (BoundSwitch(nameof(ExcludeFootnotes)) is bool footnotes) options.IncludeFootnotes = !footnotes;
        WriteObject(options);
    }
}
