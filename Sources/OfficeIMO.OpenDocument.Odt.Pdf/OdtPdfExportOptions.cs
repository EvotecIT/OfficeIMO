using PdfWord = OfficeIMO.Pdf.Word;
using OfficeIMO.Word.OpenDocument;
using WordPdf = OfficeIMO.Word.Pdf;

namespace OfficeIMO.OpenDocument.Odt.Pdf;

/// <summary>Controls OpenDocument text document to PDF conversion through the OpenDocument and PDF engines.</summary>
/// <remarks>
/// This object's <see cref="OfficeOutputOptions.LossPolicy"/> covers both stages: a loss reported by either fails the call under
/// <see cref="OfficeLossPolicy.Fail"/>. Its shared settings (loss, file conflict, culture, progress and output size) replace the
/// ones on <see cref="WordPdfOptions"/> for the call.
/// </remarks>
public sealed class OdtPdfExportOptions : OfficeOutputOptions {
    private WordOpenDocumentConversionOptions _conversionOptions = new();
    private WordPdf.WordPdfExportOptions _pdfOptions = new();

    /// <summary>OpenDocument import settings for the intermediate Word document. Under <see cref="OfficeLossPolicy.Fail"/> its loss policy is raised to at least <see cref="OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported"/>.</summary>
    public WordOpenDocumentConversionOptions ConversionOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>PDF settings for the intermediate Word document. Its shared settings are taken from this object.</summary>
    public WordPdf.WordPdfExportOptions WordPdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OdtPdfExportOptions Clone() => (OdtPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OdtPdfExportOptions {
            ConversionOptions = ConversionOptions.Clone(),
            WordPdfOptions = WordPdfOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        WordPdfOptions.Validate();
    }

    internal static OdtPdfExportOptions CreateEffective(OdtPdfExportOptions? options) {
        OdtPdfExportOptions effective = (options ?? new OdtPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.WordPdfOptions);
        effective.Validate();
        // Fail stops at the OpenDocument stage, so callers get the located OdfConversionLossException for source loss.
        if (effective.LossPolicy == OfficeLossPolicy.Fail && effective.ConversionOptions.LossPolicy == OdfConversionLossPolicy.ReportOnly) {
            effective.ConversionOptions.LossPolicy = OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported;
        }
        return effective;
    }
}

/// <summary>Controls PDF to OpenDocument text document reconstruction through the PDF and OpenDocument engines.</summary>
/// <remarks>
/// This object's <see cref="OfficeOutputOptions.LossPolicy"/> covers both stages. Its shared settings replace the ones on
/// <see cref="PdfWordOptions"/> for the call.
/// </remarks>
public sealed class PdfOdtExportOptions : OfficeOutputOptions {
    private PdfWord.PdfWordExportOptions _pdfOptions = new();
    private WordOpenDocumentConversionOptions _openDocumentOptions = new();

    /// <summary>PDF reconstruction settings for the intermediate Word document. Its shared settings are taken from this object.</summary>
    public PdfWord.PdfWordExportOptions PdfWordOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>OpenDocument export settings for the reconstructed document. Under <see cref="OfficeLossPolicy.Fail"/> its loss policy is raised to at least <see cref="OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported"/>.</summary>
    public WordOpenDocumentConversionOptions OpenDocumentOptions {
        get => _openDocumentOptions;
        set => _openDocumentOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public PdfOdtExportOptions Clone() => (PdfOdtExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PdfOdtExportOptions {
            PdfWordOptions = PdfWordOptions.Clone(),
            OpenDocumentOptions = OpenDocumentOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        PdfWordOptions.Validate();
    }

    internal static PdfOdtExportOptions CreateEffective(PdfOdtExportOptions? options) {
        PdfOdtExportOptions effective = (options ?? new PdfOdtExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.PdfWordOptions);
        effective.Validate();
        if (effective.LossPolicy == OfficeLossPolicy.Fail && effective.OpenDocumentOptions.LossPolicy == OdfConversionLossPolicy.ReportOnly) {
            effective.OpenDocumentOptions.LossPolicy = OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported;
        }
        return effective;
    }
}
