using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using PdfPowerPoint = OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using PowerPointPdf = OfficeIMO.PowerPoint.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Odp.Pdf;

public static partial class OdpPdfConverterExtensions {
    private const string Source = "Odp";

    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this OdpDocument source, OdpPdfExportOptions? options,
        CancellationToken cancellationToken) {
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        return ConvertToPdfCore(source, effective.OdpPowerPointOptions, effective.PowerPointPdfOptions, cancellationToken);
    }

    /// <summary>Converts the OpenDocument presentation to a PDF model.</summary>
    public static PdfDocument ToPdf(this OdpDocument source, OdpPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the OpenDocument presentation and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this OdpDocument source, OdpPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts the OpenDocument presentation, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this OdpDocument source,
        OdpPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the OpenDocument presentation as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdpDocument source, string path,
        OdpPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the OpenDocument presentation as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdpDocument source, Stream stream,
        OdpPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes the OpenDocument presentation as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdpDocument source, string path,
        OdpPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the OpenDocument presentation as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdpDocument source, Stream stream,
        OdpPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    internal static PdfOdpConversionResult ConvertToOdpWithEvidence(this PdfCore.PdfDocument source, PdfOdpExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdpExportOptions effective = PdfOdpExportOptions.CreateEffective(options);
        return ConvertOdpCore(source, effective.PdfPowerPointOptions, effective.PowerPointOdpOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Odp document from an opened PDF.</summary>
    public static OdpDocument ToOdp(this PdfCore.PdfDocument source, PdfOdpExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOdp(options, out report, cancellationToken));

    /// <summary>Reconstructs an Odp document from an opened PDF and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdpConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdpDocument ToOdp(this PdfCore.PdfDocument source, PdfOdpExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions effective = PdfOdpExportOptions.CreateEffective(options);
        PdfOdpConversionResult result = source.ConvertToOdpWithEvidence(effective, cancellationToken);
        report = result.Report;
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }

    /// <summary>Reconstructs an Odp document from an opened PDF, returning the model and report together.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<OdpDocument>> ToOdpAsync(this PdfCore.PdfDocument source,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdpExportOptions()).Clone();
        return await Task.Run(() => {
            OdpDocument value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdpDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Odp file from an opened PDF.</summary>
    public static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocument source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Presentation, conflict);
        var timer = Stopwatch.StartNew();
        using OdpDocument value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, path, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odp", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odp document from an opened PDF into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocument source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdpDocument value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, stream, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odp file from an opened PDF.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocument source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Presentation, conflict);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpDocument> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, path, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odp document from an opened PDF into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocument source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpDocument> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpDocument value = converted.Value;
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, stream, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    internal static PdfOdpConversionResult ConvertToOdpWithEvidence(this PdfCore.PdfDocumentReadResult source, PdfOdpExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdpExportOptions effective = PdfOdpExportOptions.CreateEffective(options);
        return ConvertOdpCore(source, effective.PdfPowerPointOptions, effective.PowerPointOdpOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Odp document from a logical PDF model.</summary>
    internal static OdpDocument ToOdp(this PdfCore.PdfDocumentReadResult source, PdfOdpExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOdp(options, out report, cancellationToken));

    /// <summary>Reconstructs an Odp document from a logical PDF model and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdpConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdpDocument ToOdp(this PdfCore.PdfDocumentReadResult source, PdfOdpExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions effective = PdfOdpExportOptions.CreateEffective(options);
        PdfOdpConversionResult result = source.ConvertToOdpWithEvidence(effective, cancellationToken);
        report = result.Report;
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }

    /// <summary>Reconstructs an Odp document from a logical PDF model, returning the model and report together.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    internal static async Task<OfficeConversionResult<OdpDocument>> ToOdpAsync(this PdfCore.PdfDocumentReadResult source,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdpExportOptions()).Clone();
        return await Task.Run(() => {
            OdpDocument value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdpDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Odp file from a logical PDF model.</summary>
    internal static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Presentation, conflict);
        var timer = Stopwatch.StartNew();
        using OdpDocument value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, path, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odp", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odp document from a logical PDF model into a caller-owned stream.</summary>
    internal static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdpDocument value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, stream, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odp file from a logical PDF model.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    internal static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Presentation, conflict);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpDocument> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, path, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odp document from a logical PDF model into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    internal static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpDocument> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpDocument value = converted.Value;
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, stream, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    private static byte[] Encode(OdpDocument value, ref OfficeConversionReport report, PdfOdpExportOptions settings, CancellationToken cancellationToken,
        string? path = null) =>
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Encode<OdfSaveOptions>(ref report, settings, save => {
            // A flat extension asks for flat XML, as saving the document itself does.
            if (path != null && OdfFlatXml.IsFlatPath(path)) save.Format = OdfFileFormat.FlatXml;
            return value.ToBytes(save, cancellationToken);
        });
}
