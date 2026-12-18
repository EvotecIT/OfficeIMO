using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates HTML-to-PDF options for Convert-OfficeDocument -To Pdf.</summary>
/// <example><summary>Convert HTML to PDF with 2 cm margins.</summary><code>Convert-OfficeDocument -Path .\Report.html -To Pdf -OutputPath .\Report.pdf -Options (New-OfficeHtmlPdfOptions -Margin 2cm)</code></example>
/// <example>
///   <summary>Print a generated HTML report.</summary>
///   <code>$pdf = New-OfficeHtmlPdfOptions -Font 'Segoe UI' -Margin 18mm -IncludeLocalResources -NoInteractiveFormControls
/// Convert-OfficeDocument -Path .\Reports\Weekly-Status.html -To Pdf -OutputPath .\Reports\Weekly-Status.pdf -Options $pdf</code>
///   <para>Includes local images and stylesheets, uses the house font and leaves form fields out.</para>
/// </example>
[Cmdlet("New", "OfficeHtmlPdfOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(HtmlPdfExportOptions))]
public sealed class NewOfficeHtmlPdfOptionsCommand : OfficeCmdlet {
    /// <summary>Existing options to start from; they are copied, not changed.</summary>
    [Parameter(ParameterSetName = "Default", ValueFromPipeline = true)]
    [OfficeOptionsTransformation(typeof(HtmlPdfExportOptions))]
    public HtmlPdfExportOptions? BaseOptions { get; set; }
    /// <summary>PDF creation settings for the output document.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeOptionsTransformation(typeof(PdfCreateOptions))]
    public PdfCreateOptions? PdfOptions { get; set; }
    /// <summary>Default font family for text without a font.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string? Font { get; set; }
    /// <summary>Page margin on all sides.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeLengthTransformation]
    public OfficeLength? Margin { get; set; }
    /// <summary>Allow the HTML to load images and stylesheets from local files.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter IncludeLocalResources { get; set; }
    /// <summary>Render form controls as static content instead of PDF form fields.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter NoInteractiveFormControls { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = BaseOptions?.Clone() ?? new HtmlPdfExportOptions();
        if (PdfOptions != null) options.PdfOptions = PdfOptions.Clone();
        if (Font != null) options.DefaultFontFamily = Font;
        if (Margin.HasValue) options.Margins = HtmlRenderMargins.All(Margin.Value.ToPixels());
        if (BoundSwitch(nameof(IncludeLocalResources)) is bool local) options.PdfOptions.ResourcePolicy.AllowLocalFileAccess = local;
        if (BoundSwitch(nameof(NoInteractiveFormControls)) is bool disabled) options.InteractiveFormControls = !disabled;
        WriteObject(options);
    }
}
