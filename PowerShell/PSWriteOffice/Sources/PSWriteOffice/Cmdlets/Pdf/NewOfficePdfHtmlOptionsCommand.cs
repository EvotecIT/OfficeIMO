using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates native semantic or positioned PDF-to-HTML export settings.</summary>
/// <example><summary>Create positioned review HTML with the source links and form fields.</summary>
/// <code>$options = New-OfficePdfHtmlOptions -Profile PositionedReview
/// Convert-OfficeDocument -Path ./Review.pdf -To Html -OutputPath ./Review.html -Options $options</code></example>
/// <example><summary>Export a fragment without source metadata or page containers.</summary>
/// <code>$options = New-OfficePdfHtmlOptions -Shell Fragment -NoMetadata -NoPageContainers
/// Convert-OfficeDocument -Path ./Report.pdf -To Html -AsString -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficePdfHtmlOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PdfHtmlExportOptions))]
public sealed class NewOfficePdfHtmlOptionsCommand : OfficeCmdlet {
    /// <summary>Semantic content or positioned, inert review HTML; semantic is the default.</summary>
    [Parameter(ParameterSetName = "Default")]
    public PdfHtmlProfile Profile { get; set; } = PdfHtmlProfile.Semantic;
    /// <summary>Embed detected images (Auto, the default, or Embedded), show a Placeholder, or leave them out with None.</summary>
    [Parameter]
    public OfficeImageExportMode? ImageExportMode { get; set; }
    /// <summary>Maximum source image bytes embedded in the HTML; zero embeds no nonempty image.</summary>
    [Parameter, ValidateRange(0, long.MaxValue)]
    public long? MaxEmbeddedImageBytes { get; set; }
    /// <summary>Exclude source document metadata.</summary>
    [Parameter]
    public SwitchParameter NoMetadata { get; set; }
    /// <summary>Omit semantic page wrappers and page-number metadata.</summary>
    [Parameter]
    public SwitchParameter NoPageContainers { get; set; }
    /// <summary>Include inert link annotations; positioned review enables them by default.</summary>
    [Parameter]
    public SwitchParameter IncludeLinkAnnotations { get; set; }
    /// <summary>Include inert form-widget projections; positioned review enables them by default.</summary>
    [Parameter]
    public SwitchParameter IncludeFormWidgets { get; set; }
    /// <summary>Layout style of the built-in stylesheet; Report is the default.</summary>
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
    /// <summary>Document title; it replaces the title stored in the PDF.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? Title { get; set; }
    /// <summary>Document title used when the source PDF has no title.</summary>
    [Parameter, AllowEmptyString, ValidateNotNull]
    public string? TitleFallback { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!System.Enum.IsDefined(typeof(PdfHtmlProfile), Profile))
            throw new PSArgumentException("Unsupported PDF HTML profile.");
        if (ImageExportMode.HasValue && !System.Enum.IsDefined(typeof(OfficeImageExportMode), ImageExportMode.Value))
            throw new PSArgumentException("Unsupported PDF HTML image export mode.");
        var options = Profile == PdfHtmlProfile.PositionedReview
            ? PdfHtmlExportOptions.CreatePositionedReviewProfile()
            : new PdfHtmlExportOptions();
        options.IncludeMetadata = !NoMetadata.IsPresent;
        options.IncludePageContainers = !NoPageContainers.IsPresent;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Style))) options.Style = Style;
        if (Theme != null) options.Theme = Theme.Resolve(OfficeTheme.FromDocument);
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Shell))) options.DocumentOutput.Shell = Shell;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(DefaultStyles))) options.DocumentOutput.DefaultStyles = DefaultStyles;
        if (StylesheetHref != null) options.DocumentOutput.StylesheetHref = StylesheetHref;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(IncludeLinkAnnotations)))
            options.IncludeLinkAnnotations = IncludeLinkAnnotations.IsPresent;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(IncludeFormWidgets)))
            options.IncludeFormWidgets = IncludeFormWidgets.IsPresent;
        if (ImageExportMode.HasValue) options.ImageExportMode = ImageExportMode.Value;
        if (MaxEmbeddedImageBytes.HasValue) options.MaxEmbeddedImageBytes = MaxEmbeddedImageBytes.Value;
        if (TitleFallback != null) options.DocumentOutput.TitleFallback = TitleFallback;
        if (Title != null) options.DocumentOutput.Title = Title;
        WriteObject(options);
    }
}
