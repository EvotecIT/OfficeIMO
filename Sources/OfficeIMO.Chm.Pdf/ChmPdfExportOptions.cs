using OfficeIMO.Html.Pdf;

namespace OfficeIMO.Chm;

/// <summary>Controls CHM-to-PDF conversion: topic selection and limits, and the HTML-to-PDF rendering of each topic.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Report"/> and is the one loss switch
/// for the call. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the merged PDF. CHM to PDF reports no progress and
/// formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ChmPdfExportOptions : OfficeOutputOptions {
    private ChmConversionOptions _conversionOptions = new ChmConversionOptions();
    private HtmlPdfExportOptions _htmlPdfOptions = new HtmlPdfExportOptions();

    /// <summary>Topic selection and HTML limits shared with the other CHM converters. The output settings of this conversion replace the ones set here.</summary>
    public ChmConversionOptions ConversionOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// HTML-to-PDF rendering settings applied to each topic, including the PDF writer settings and encryption in
    /// <see cref="HtmlPdfExportOptions.PdfOptions"/>. The loss policy, file conflict, culture, progress and output byte
    /// limit of these CHM options apply to the whole call and replace the values set here.
    /// </summary>
    public HtmlPdfExportOptions HtmlPdfOptions {
        get => _htmlPdfOptions;
        set => _htmlPdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ChmPdfExportOptions Clone() => (ChmPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ChmPdfExportOptions {
            ConversionOptions = ConversionOptions.Clone(),
            HtmlPdfOptions = HtmlPdfOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("CHM to PDF");
        if (Progress != null) throw new ArgumentException("CHM to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        HtmlPdfOptions.Validate();
    }

    /// <summary>The validated copy one conversion works on, with this call's shared settings on the topic options.</summary>
    internal static ChmPdfExportOptions CreateEffective(ChmPdfExportOptions? options) {
        ChmPdfExportOptions effective = (options ?? new ChmPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.ConversionOptions);
        // Loss is reported and rejected once, for the whole conversion.
        effective.ConversionOptions.LossPolicy = OfficeLossPolicy.Report;
        effective.CopyOutputOptionsTo(effective.HtmlPdfOptions);
        effective.Validate();
        return effective;
    }
}
