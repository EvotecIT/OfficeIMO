using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Creates RTF-to-HTML options for Convert-OfficeDocument.</summary>
/// <example><summary>Convert RTF to HTML with the stylesheet in its own file.</summary>
/// <code>$options = New-OfficeRtfHtmlOptions -DefaultStyles ExternalFile
/// Convert-OfficeDocument -Path ./Letter.rtf -To Html -OutputPath ./Letter.html -Options $options</code></example>
/// <example><summary>Keep the images of a trusted RTF file and convert its plain-text body.</summary>
/// <code>$options = New-OfficeRtfHtmlOptions -ImageExportMode Embedded -NoEncapsulatedHtml
/// Convert-OfficeDocument -Path ./Message.rtf -To Html -OutputPath ./Message.html -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficeRtfHtmlOptions")]
[OutputType(typeof(RtfHtmlExportOptions))]
public sealed class NewOfficeRtfHtmlOptionsCommand : OfficeCmdlet {
    /// <summary>Layout style of the built-in stylesheet; WordLike is the default.</summary>
    [Parameter]
    public OfficeVisualThemeKind Style { get; set; }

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

    /// <summary>Page title. Without it the RTF title is used.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? Title { get; set; }

    /// <summary>Leave the RTF document properties, such as its title and author, out of the HTML head. A -Title is still written.</summary>
    [Parameter]
    public SwitchParameter NoMetadata { get; set; }

    /// <summary>Convert the RTF body even when the file carries the original Outlook HTML. By default that HTML is used.</summary>
    [Parameter]
    public SwitchParameter NoEncapsulatedHtml { get; set; }

    /// <summary>How images are written: None, the default, leaves them out and reports each one; Embedded or Auto writes them into the page as data URIs.</summary>
    [Parameter]
    public OfficeImageExportMode ImageExportMode { get; set; }

    /// <summary>Largest image in bytes that is embedded. Larger images are left out and reported. Defaults to 1,000,000.</summary>
    [Parameter, ValidateRange(0, long.MaxValue)]
    public long MaxEmbeddedImageBytes { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new RtfHtmlExportOptions {
            IncludeMetadata = !NoMetadata.IsPresent,
            PreferEncapsulatedHtml = !NoEncapsulatedHtml.IsPresent
        };
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Style))) options.Style = Style;
        if (Theme != null) options.Theme = Theme.Resolve(OfficeTheme.FromDocument);
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Shell))) options.DocumentOutput.Shell = Shell;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(DefaultStyles))) options.DocumentOutput.DefaultStyles = DefaultStyles;
        if (StylesheetHref != null) options.DocumentOutput.StylesheetHref = StylesheetHref;
        if (Title != null) options.DocumentOutput.Title = Title;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(ImageExportMode))) options.ImageExportMode = ImageExportMode;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MaxEmbeddedImageBytes))) options.MaxEmbeddedImageBytes = MaxEmbeddedImageBytes;
        WriteObject(options);
    }
}
