using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.Pdf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Creates native PowerPoint-to-PDF options for Convert-OfficeDocument.</summary>
/// <example><summary>Create a three-slide handout.</summary>
/// <code>$options = New-OfficePowerPointPdfOptions -PageLayout Handouts -HandoutSlidesPerPage 3 -Content Default, HiddenSlides
/// Convert-OfficeDocument -Path ./Briefing.pptx -To Pdf -OutputPath ./Briefing.pdf -Options $options</code></example>
/// <example><summary>Omit charts and SmartArt from a review copy.</summary>
/// <code>$options = New-OfficePowerPointPdfOptions -Content Pictures, AutoShapes, TextBoxes, SlideBackgrounds, Tables, SpeakerNotes -Font Aptos
/// Convert-OfficeDocument -Path ./Briefing.pptx -To Pdf -OutputPath ./Review.pdf -Options $options</code></example>
[Cmdlet(VerbsCommon.New, "OfficePowerPointPdfOptions", DefaultParameterSetName = "Default")]
[OutputType(typeof(PowerPointPdfExportOptions))]
public sealed class NewOfficePowerPointPdfOptionsCommand : OfficeCmdlet {
    /// <summary>Underlying low-level OfficeIMO PDF options.</summary>
    [Parameter(ParameterSetName = "Default")]
    public OfficeIMO.Pdf.PdfCreateOptions? PdfOptions { get; set; }

    /// <summary>Default font family used when the presentation does not specify one.</summary>
    [Parameter]
    public string? Font { get; set; }

    /// <summary>
    /// Slide content drawn in the PDF: Pictures, AutoShapes, TextBoxes, SlideBackgrounds, Tables, Charts, SmartArt,
    /// SpeakerNotes, HiddenSlides and HiddenShapes. Defaults to Default (everything except hidden slides and shapes);
    /// All adds them.
    /// </summary>
    [Parameter]
    public PowerPointPdfContent Content { get; set; }

    /// <summary>PDF page layout, such as slides, notes, or handouts.</summary>
    [Parameter]
    public PowerPointPdfPageLayout? PageLayout { get; set; }

    /// <summary>Number of slides on each handout page.</summary>
    [Parameter]
    [ValidateRange(1, 9)]
    public int? HandoutSlidesPerPage { get; set; }

    /// <summary>Maximum nested group-shape depth to render.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int? MaxGroupShapeDepth { get; set; }

    /// <summary>How pictures fit their shape bounds.</summary>
    [Parameter]
    public OfficeImageFit? PictureFit { get; set; }

    /// <summary>Report pictures whose requested fit distorts their aspect ratio.</summary>
    [Parameter]
    public SwitchParameter WarnOnPictureAspectRatioDistortion { get; set; }

    /// <summary>Chart visual style override.</summary>
    [Parameter]
    public OfficeChartStyle? ChartStyle { get; set; }

    /// <summary>Chart layout override.</summary>
    [Parameter]
    public OfficeChartLayout? ChartLayout { get; set; }

    /// <summary>Chart handling: Strict (default) skips charts with formatting that cannot be drawn exactly; BestEffort draws the closest approximation and reports chart-approximation warnings.</summary>
    [Parameter]
    public OfficeChartFidelity? ChartFidelity { get; set; }

    /// <summary>Allow embedding fonts discovered on the current system.</summary>
    [Parameter]
    public SwitchParameter AllowSystemFontEmbedding { get; set; }

    /// <summary>Allow embedding installed fonts selected by a trusted presentation. System-font embedding must also be enabled.</summary>
    [Parameter]
    public SwitchParameter AllowDocumentFontEmbedding { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new PowerPointPdfExportOptions();
        if (PdfOptions != null) options.PdfOptions = PdfOptions.Clone();
        if (!string.IsNullOrWhiteSpace(Font)) options.PdfOptions.FontFamily = Font;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Content))) options.Content = Content;
        if (PageLayout.HasValue) options.PageLayout = PageLayout.Value;
        if (HandoutSlidesPerPage.HasValue) options.HandoutSlidesPerPage = HandoutSlidesPerPage.Value;
        if (MaxGroupShapeDepth.HasValue) options.MaxGroupShapeDepth = MaxGroupShapeDepth.Value;
        if (PictureFit.HasValue) options.PictureFit = PictureFit.Value;
        if (BoundSwitch(nameof(WarnOnPictureAspectRatioDistortion)) is bool warn) options.WarnOnPictureAspectRatioDistortion = warn;
        if (ChartStyle != null) options.ChartRendering.Style = ChartStyle;
        if (ChartLayout != null) options.ChartRendering.Layout = ChartLayout;
        if (ChartFidelity.HasValue) options.ChartRendering.Fidelity = ChartFidelity.Value;
        if (BoundSwitch(nameof(AllowSystemFontEmbedding)) is bool systemFonts) options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding = systemFonts;
        if (BoundSwitch(nameof(AllowDocumentFontEmbedding)) is bool documentFonts) options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = documentFonts;
        WriteObject(options);
    }

}
