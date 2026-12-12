using PdfPowerPoint = OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using PowerPointPdf = OfficeIMO.PowerPoint.Pdf;

namespace OfficeIMO.OpenDocument.Odp.Pdf;

/// <summary>Controls OpenDocument presentation to PDF conversion through the OpenDocument and PDF engines.</summary>
/// <remarks>
/// This object's <see cref="OfficeOutputOptions.LossPolicy"/> covers both stages: a loss reported by either fails the call under
/// <see cref="OfficeLossPolicy.Fail"/>. Its shared settings (loss, file conflict, culture, progress and output size) replace the
/// ones on <see cref="PowerPointPdfOptions"/> for the call.
/// </remarks>
public sealed class OdpPdfExportOptions : OfficeOutputOptions {
    private PowerPointOpenDocumentConversionOptions _conversionOptions = new();
    private PowerPointPdf.PowerPointPdfExportOptions _pdfOptions = new();

    /// <summary>OpenDocument import settings for the intermediate PowerPoint document. Under <see cref="OfficeLossPolicy.Fail"/> its loss policy is raised to at least <see cref="OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported"/>.</summary>
    public PowerPointOpenDocumentConversionOptions ConversionOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>PDF settings for the intermediate PowerPoint document. Its shared settings are taken from this object.</summary>
    public PowerPointPdf.PowerPointPdfExportOptions PowerPointPdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OdpPdfExportOptions Clone() => (OdpPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OdpPdfExportOptions {
            ConversionOptions = ConversionOptions.Clone(),
            PowerPointPdfOptions = PowerPointPdfOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        PowerPointPdfOptions.Validate();
    }

    internal static OdpPdfExportOptions CreateEffective(OdpPdfExportOptions? options) {
        OdpPdfExportOptions effective = (options ?? new OdpPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.PowerPointPdfOptions);
        effective.Validate();
        // Fail stops at the OpenDocument stage, so callers get the located OdfConversionLossException for source loss.
        if (effective.LossPolicy == OfficeLossPolicy.Fail && effective.ConversionOptions.LossPolicy == OdfConversionLossPolicy.ReportOnly) {
            effective.ConversionOptions.LossPolicy = OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported;
        }
        return effective;
    }
}

/// <summary>Controls PDF to OpenDocument presentation reconstruction through the PDF and OpenDocument engines.</summary>
/// <remarks>
/// This object's <see cref="OfficeOutputOptions.LossPolicy"/> covers both stages. Its shared settings replace the ones on
/// <see cref="PdfPowerPointOptions"/> for the call.
/// </remarks>
public sealed class PdfOdpExportOptions : OfficeOutputOptions {
    private PdfPowerPoint.PdfPowerPointExportOptions _pdfOptions = new();
    private PowerPointOpenDocumentConversionOptions _openDocumentOptions = new();

    /// <summary>PDF reconstruction settings for the intermediate PowerPoint document. Its shared settings are taken from this object.</summary>
    public PdfPowerPoint.PdfPowerPointExportOptions PdfPowerPointOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>OpenDocument export settings for the reconstructed document. Under <see cref="OfficeLossPolicy.Fail"/> its loss policy is raised to at least <see cref="OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported"/>.</summary>
    public PowerPointOpenDocumentConversionOptions OpenDocumentOptions {
        get => _openDocumentOptions;
        set => _openDocumentOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public PdfOdpExportOptions Clone() => (PdfOdpExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PdfOdpExportOptions {
            PdfPowerPointOptions = PdfPowerPointOptions.Clone(),
            OpenDocumentOptions = OpenDocumentOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        PdfPowerPointOptions.Validate();
    }

    internal static PdfOdpExportOptions CreateEffective(PdfOdpExportOptions? options) {
        PdfOdpExportOptions effective = (options ?? new PdfOdpExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.PdfPowerPointOptions);
        effective.Validate();
        if (effective.LossPolicy == OfficeLossPolicy.Fail && effective.OpenDocumentOptions.LossPolicy == OdfConversionLossPolicy.ReportOnly) {
            effective.OpenDocumentOptions.LossPolicy = OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported;
        }
        return effective;
    }
}
