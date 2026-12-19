using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using PdfExcel = OfficeIMO.Pdf.Excel;
using OfficeIMO.Excel.OpenDocument;
using ExcelPdf = OfficeIMO.Excel.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Ods.Pdf;

public static partial class OdsPdfConverterExtensions {
    private const string Source = "Ods";

    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this OdsDocument source, OdsPdfExportOptions? options,
        CancellationToken cancellationToken) {
        OdsPdfExportOptions effective = OdsPdfExportOptions.CreateEffective(options);
        return ConvertToPdfCore(source, effective.OdsExcelOptions, effective.ExcelPdfOptions, cancellationToken);
    }

    /// <summary>Converts the OpenDocument spreadsheet to a PDF model.</summary>
    public static PdfDocument ToPdf(this OdsDocument source, OdsPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the OpenDocument spreadsheet and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this OdsDocument source, OdsPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OdsPdfExportOptions effective = OdsPdfExportOptions.CreateEffective(options);
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts the OpenDocument spreadsheet, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this OdsDocument source,
        OdsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdsPdfExportOptions effective = OdsPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the OpenDocument spreadsheet as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdsDocument source, string path,
        OdsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdsPdfExportOptions effective = OdsPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the OpenDocument spreadsheet as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdsDocument source, Stream stream,
        OdsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdsPdfExportOptions effective = OdsPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes the OpenDocument spreadsheet as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdsDocument source, string path,
        OdsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdsPdfExportOptions effective = OdsPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the OpenDocument spreadsheet as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdsDocument source, Stream stream,
        OdsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdsPdfExportOptions effective = OdsPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => source.ConvertToPdfWithEvidence(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    internal static PdfOdsConversionResult ConvertToOdsWithEvidence(this PdfCore.PdfDocument source, PdfOdsExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdsExportOptions effective = PdfOdsExportOptions.CreateEffective(options);
        return ConvertOdsCore(source, effective.PdfExcelOptions, effective.ExcelOdsOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Ods document from an opened PDF.</summary>
    public static OdsDocument ToOds(this PdfCore.PdfDocument source, PdfOdsExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOds(options, out report, cancellationToken));

    /// <summary>Reconstructs an Ods document from an opened PDF and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdsConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdsDocument ToOds(this PdfCore.PdfDocument source, PdfOdsExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfOdsExportOptions effective = PdfOdsExportOptions.CreateEffective(options);
        PdfOdsConversionResult result = source.ConvertToOdsWithEvidence(effective, cancellationToken);
        report = result.Report;
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }

    /// <summary>Reconstructs an Ods document from an opened PDF, returning the model and report together.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<OdsDocument>> ToOdsAsync(this PdfCore.PdfDocument source,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdsExportOptions()).Clone();
        return await Task.Run(() => {
            OdsDocument value = source.ToOds(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdsDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Ods file from an opened PDF.</summary>
    public static OfficeConversionReport SaveAsOds(this PdfCore.PdfDocument source, string path,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Spreadsheet, conflict);
        var timer = Stopwatch.StartNew();
        using OdsDocument value = source.ToOds(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, path, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Ods", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Ods document from an opened PDF into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsOds(this PdfCore.PdfDocument source, Stream stream,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdsDocument value = source.ToOds(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, stream, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Ods", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Ods file from an opened PDF.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdsAsync(this PdfCore.PdfDocument source, string path,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Spreadsheet, conflict);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdsDocument> converted = await source.ToOdsAsync(options, cancellationToken).ConfigureAwait(false);
        using OdsDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, path, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Ods", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Ods document from an opened PDF into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdsAsync(this PdfCore.PdfDocument source, Stream stream,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdsDocument> converted = await source.ToOdsAsync(options, cancellationToken).ConfigureAwait(false);
        using OdsDocument value = converted.Value;
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, stream, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Ods", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    internal static PdfOdsConversionResult ConvertToOdsWithEvidence(this PdfCore.PdfDocumentReadResult source, PdfOdsExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdsExportOptions effective = PdfOdsExportOptions.CreateEffective(options);
        return ConvertOdsCore(source, effective.PdfExcelOptions, effective.ExcelOdsOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Ods document from a logical PDF model.</summary>
    internal static OdsDocument ToOds(this PdfCore.PdfDocumentReadResult source, PdfOdsExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOds(options, out report, cancellationToken));

    /// <summary>Reconstructs an Ods document from a logical PDF model and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdsConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdsDocument ToOds(this PdfCore.PdfDocumentReadResult source, PdfOdsExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PdfOdsExportOptions effective = PdfOdsExportOptions.CreateEffective(options);
        PdfOdsConversionResult result = source.ConvertToOdsWithEvidence(effective, cancellationToken);
        report = result.Report;
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }

    /// <summary>Reconstructs an Ods document from a logical PDF model, returning the model and report together.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    internal static async Task<OfficeConversionResult<OdsDocument>> ToOdsAsync(this PdfCore.PdfDocumentReadResult source,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdsExportOptions()).Clone();
        return await Task.Run(() => {
            OdsDocument value = source.ToOds(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdsDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Ods file from a logical PDF model.</summary>
    internal static OfficeConversionReport SaveAsOds(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Spreadsheet, conflict);
        var timer = Stopwatch.StartNew();
        using OdsDocument value = source.ToOds(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, path, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Ods", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Ods document from a logical PDF model into a caller-owned stream.</summary>
    internal static OfficeConversionReport SaveAsOds(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdsDocument value = source.ToOds(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Save(report, stream, bytes, settings, cancellationToken);
        return new OfficeConversionReport("Pdf", "Ods", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Ods file from a logical PDF model.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    internal static async Task<OfficeConversionReport> SaveAsOdsAsync(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        OdfDocument.RequireDestination(path, OdfDocumentKind.Spreadsheet, conflict);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdsDocument> converted = await source.ToOdsAsync(options, cancellationToken).ConfigureAwait(false);
        using OdsDocument value = converted.Value;
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken, path);
        report = await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, path, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Ods", report.OutputPath, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Ods document from a logical PDF model into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    internal static async Task<OfficeConversionReport> SaveAsOdsAsync(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdsExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdsDocument> converted = await source.ToOdsAsync(options, cancellationToken).ConfigureAwait(false);
        using OdsDocument value = converted.Value;
        PdfOdsExportOptions settings = options ?? new PdfOdsExportOptions();
        OfficeConversionReport report = converted.Report;
        byte[] bytes = Encode(value, ref report, settings, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(report, stream, bytes, settings, cancellationToken).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Ods", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    private static byte[] Encode(OdsDocument value, ref OfficeConversionReport report, PdfOdsExportOptions settings, CancellationToken cancellationToken,
        string? path = null) =>
        global::OfficeIMO.Core.Internal.OfficeConversionOutput.Encode<OdfSaveOptions>(ref report, settings, save => {
            // A flat extension asks for flat XML, as saving the document itself does.
            if (path != null && OdfFlatXml.IsFlatPath(path)) save.Format = OdfFileFormat.FlatXml;
            return value.ToBytes(save, cancellationToken);
        });
}
