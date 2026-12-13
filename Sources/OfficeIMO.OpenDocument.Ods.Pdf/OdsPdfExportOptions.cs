using PdfExcel = OfficeIMO.Pdf.Excel;
using OfficeIMO.Excel.OpenDocument;
using ExcelPdf = OfficeIMO.Excel.Pdf;

namespace OfficeIMO.OpenDocument.Ods.Pdf;

/// <summary>Controls OpenDocument spreadsheet to PDF conversion through the OpenDocument and PDF engines.</summary>
/// <remarks>
/// This object's <see cref="OfficeOutputOptions.LossPolicy"/> covers both stages: a loss reported by either fails the call under
/// <see cref="OfficeLossPolicy.Fail"/>. Its shared settings (loss, file conflict, culture, progress and output size) replace the
/// ones on <see cref="ExcelPdfOptions"/> for the call.
/// </remarks>
public sealed class OdsPdfExportOptions : OfficeOutputOptions {
    private ExcelOpenDocumentConversionOptions _conversionOptions = new();
    private ExcelPdf.ExcelPdfExportOptions _pdfOptions = new();

    /// <summary>OpenDocument import settings for the intermediate Excel document. Its loss policy is taken from this object.</summary>
    public ExcelOpenDocumentConversionOptions ConversionOptions {
        get => _conversionOptions;
        set => _conversionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>PDF settings for the intermediate Excel document. Its shared settings are taken from this object.</summary>
    public ExcelPdf.ExcelPdfExportOptions ExcelPdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OdsPdfExportOptions Clone() => (OdsPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OdsPdfExportOptions {
            ConversionOptions = ConversionOptions.Clone(),
            ExcelPdfOptions = ExcelPdfOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        ConversionOptions.Validate();
        ExcelPdfOptions.Validate();
    }

    internal static OdsPdfExportOptions CreateEffective(OdsPdfExportOptions? options) {
        OdsPdfExportOptions effective = (options ?? new OdsPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.ExcelPdfOptions);
        // Fail stops at the OpenDocument stage, so callers get the located OdfConversionLossException for source loss.
        effective.ConversionOptions.LossPolicy = effective.LossPolicy;
        effective.Validate();
        return effective;
    }
}

/// <summary>Controls PDF to OpenDocument spreadsheet reconstruction through the PDF and OpenDocument engines.</summary>
/// <remarks>
/// This object's <see cref="OfficeOutputOptions.LossPolicy"/> covers both stages. Its shared settings replace the ones on
/// <see cref="PdfExcelOptions"/> for the call.
/// </remarks>
public sealed class PdfOdsExportOptions : OfficeOutputOptions {
    private PdfExcel.PdfExcelExportOptions _pdfOptions = new();
    private ExcelOpenDocumentConversionOptions _openDocumentOptions = new();

    /// <summary>PDF reconstruction settings for the intermediate Excel document. Its shared settings are taken from this object.</summary>
    public PdfExcel.PdfExcelExportOptions PdfExcelOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>OpenDocument export settings for the reconstructed document. Its loss policy is taken from this object.</summary>
    public ExcelOpenDocumentConversionOptions OpenDocumentOptions {
        get => _openDocumentOptions;
        set => _openDocumentOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public PdfOdsExportOptions Clone() => (PdfOdsExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PdfOdsExportOptions {
            PdfExcelOptions = PdfExcelOptions.Clone(),
            OpenDocumentOptions = OpenDocumentOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        OpenDocumentOptions.Validate();
        PdfExcelOptions.Validate();
    }

    internal static PdfOdsExportOptions CreateEffective(PdfOdsExportOptions? options) {
        PdfOdsExportOptions effective = (options ?? new PdfOdsExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.PdfExcelOptions);
        effective.Validate();
        effective.OpenDocumentOptions.LossPolicy = effective.LossPolicy;
        return effective;
    }
}
