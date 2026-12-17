using OfficeIMO.Drawing;
using OfficeIMO.Html.Pdf;

namespace OfficeIMO.Mhtml;

/// <summary>
/// Controls page image export of a <see cref="MhtmlDocument"/>, which lays the document out as PDF pages and renders them.
/// <see cref="OfficeImageExportOptions.PageSelector"/> selects pages by position in the laid-out document.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class MhtmlImageExportOptions : OfficeImageExportOptions {
    private HtmlPdfExportOptions _layoutOptions = new HtmlPdfExportOptions();

    /// <inheritdoc />
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>
    /// Gets or sets the page-layout settings shared with PDF export. Loss handling belongs to these image options
    /// (<see cref="OfficeOutputOptions.LossPolicy"/>), so validation rejects layout options that set it.
    /// <see cref="OfficeImageExportOptions.Fonts"/> and the text shaping settings are laid over the layout's own font configuration.
    /// </summary>
    public HtmlPdfExportOptions LayoutOptions {
        get => _layoutOptions;
        set => _layoutOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent options snapshot.</summary>
    public new MhtmlImageExportOptions Clone() => (MhtmlImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        MhtmlImageExportOptions clone = CopyImageExportOptionsTo(new MhtmlImageExportOptions());
        clone.LayoutOptions = LayoutOptions.Clone();
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (LayoutOptions.LossPolicy != OfficeLossPolicy.Report) {
            throw new ArgumentException("Image export reads loss handling from LossPolicy; leave LayoutOptions.LossPolicy at Report.",
                nameof(LayoutOptions));
        }
    }

    /// <summary>The page-image settings the PDF renderer works with; progress and reports stay with the outer call.</summary>
    internal OfficeIMO.Pdf.PdfImageExportOptions ToPdfImageOptions() {
        OfficeIMO.Pdf.PdfImageExportOptions pdf = CopyImageExportOptionsTo(new OfficeIMO.Pdf.PdfImageExportOptions());
        pdf.OnReport = null;
        return pdf;
    }
}
