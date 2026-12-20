using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using PdfWord = OfficeIMO.Pdf.Word;
using OfficeIMO.Word.OpenDocument;
using WordPdf = OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Odt.Pdf;

public static partial class OdtPdfConverterExtensions {
    private const string Source = "Odt";

    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this OdtDocument source, OdtPdfExportOptions? options,
        CancellationToken cancellationToken) {
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        return ConvertToPdfCore(source, effective.OdtWordOptions, effective.WordPdfOptions, cancellationToken);
    }

    /// <summary>Converts the OpenDocument text document to a PDF model.</summary>
    public static PdfDocument ToPdf(this OdtDocument source, OdtPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the OpenDocument text document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this OdtDocument source, OdtPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts the OpenDocument text document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this OdtDocument source,
        OdtPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the OpenDocument text document as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdtDocument source, string path,
        OdtPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the OpenDocument text document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdtDocument source, Stream stream,
        OdtPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes the OpenDocument text document as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdtDocument source, string path,
        OdtPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the OpenDocument text document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdtDocument source, Stream stream,
        OdtPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    internal static PdfOdtConversionResult ConvertToOdtWithEvidence(this PdfCore.PdfDocument source, PdfOdtExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdtExportOptions effective = PdfOdtExportOptions.CreateEffective(options);
        return ConvertOdtCore(source, effective.PdfWordOptions, effective.WordOdtOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Odt document from an opened PDF.</summary>
    public static OdtDocument ToOdt(this PdfCore.PdfDocument source, PdfOdtExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOdt(options, out report, cancellationToken));

    /// <summary>Reconstructs an Odt document from an opened PDF and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdtConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdtDocument ToOdt(this PdfCore.PdfDocument source, PdfOdtExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions effective = PdfOdtExportOptions.CreateEffective(options);
        PdfOdtConversionResult result = source.ConvertToOdtWithEvidence(effective, cancellationToken);
        report = result.Report;
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }

    /// <summary>Reconstructs an Odt document from an opened PDF, returning the model and report together.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<OdtDocument>> ToOdtAsync(this PdfCore.PdfDocument source,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdtExportOptions()).Clone();
        return await Task.Run(() => {
            OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdtDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Odt file from an opened PDF.</summary>
    public static OfficeConversionReport SaveAsOdt(this PdfCore.PdfDocument source, string path,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Text, conflict);
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, path, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odt", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odt document from an opened PDF into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsOdt(this PdfCore.PdfDocument source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, stream, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odt file from an opened PDF.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocument source, string path,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Text, conflict);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, path, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odt document from an opened PDF into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocument source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, stream, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    internal static PdfOdtConversionResult ConvertToOdtWithEvidence(this PdfCore.PdfDocumentReadResult source, PdfOdtExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdtExportOptions effective = PdfOdtExportOptions.CreateEffective(options);
        return ConvertOdtCore(source, effective.PdfWordOptions, effective.WordOdtOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Odt document from a logical PDF model.</summary>
    internal static OdtDocument ToOdt(this PdfCore.PdfDocumentReadResult source, PdfOdtExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOdt(options, out report, cancellationToken));

    /// <summary>Reconstructs an Odt document from a logical PDF model and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdtConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdtDocument ToOdt(this PdfCore.PdfDocumentReadResult source, PdfOdtExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions effective = PdfOdtExportOptions.CreateEffective(options);
        PdfOdtConversionResult result = source.ConvertToOdtWithEvidence(effective, cancellationToken);
        report = result.Report;
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }

    /// <summary>Reconstructs an Odt document from a logical PDF model, returning the model and report together.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    internal static async Task<OfficeConversionResult<OdtDocument>> ToOdtAsync(this PdfCore.PdfDocumentReadResult source,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdtExportOptions()).Clone();
        return await Task.Run(() => {
            OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdtDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Odt file from a logical PDF model.</summary>
    internal static OfficeConversionReport SaveAsOdt(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Text, conflict);
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, path, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odt", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odt document from a logical PDF model into a caller-owned stream.</summary>
    internal static OfficeConversionReport SaveAsOdt(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, stream, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odt file from a logical PDF model.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    internal static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Text, conflict);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, path, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odt document from a logical PDF model into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    internal static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, stream, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    private static byte[] Encode(OdtDocument value, ref OfficeConversionReport report, PdfOdtExportOptions settings, CancellationToken cancellationToken,
        string? path = null) =>
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Encode<OdfSaveOptions>(ref report, settings, save => {
            // A flat extension asks for flat XML, as saving the document itself does.
            if (path != null && OdfFlatXml.IsFlatPath(path)) save.Format = OdfFileFormat.FlatXml;
            return value.ToBytes(save, cancellationToken);
        });
}
