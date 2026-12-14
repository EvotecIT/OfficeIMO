using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using PdfWord = OfficeIMO.Pdf.Word;
using OfficeIMO.Word.OpenDocument;
using WordPdf = OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Odt.Pdf;

public static partial class OdtPdfConversionExtensions {
    private const string Source = "Odt";

    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this OdtDocument source, OdtPdfExportOptions? options,
        CancellationToken cancellationToken) {
        OdtPdfExportOptions effective = OdtPdfExportOptions.CreateEffective(options);
        return ConvertToPdfCore(source, effective.ConversionOptions, effective.WordPdfOptions, cancellationToken);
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
        return ConvertOdtCore(source, effective.PdfWordOptions, effective.OpenDocumentOptions, cancellationToken);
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
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        string written = fullPath;
        // The file is built in memory first so FileConflict decides what happens to an existing file.
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => {
            using var staged = new MemoryStream();
            value.Save(staged, cancellationToken: cancellationToken);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytes(fullPath, staged.ToArray(), conflict);
        });
        return new OfficeConversionReport("Pdf", "Odt", written, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odt document from an opened PDF into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsOdt(this PdfCore.PdfDocument source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => SaveWithinLimit(value, stream, (options ?? new PdfOdtExportOptions()).MaxOutputBytes, cancellationToken));
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odt file from an opened PDF.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocument source, string path,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        string written = fullPath;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report, async () => {
            using var staged = new MemoryStream();
            await value.SaveAsync(staged, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = await global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytesAsync(fullPath, staged.ToArray(), conflict, cancellationToken).ConfigureAwait(false);
        }).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", written, 0, timer.Elapsed, converted.Report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odt document from an opened PDF into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocument source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report,
            () => SaveWithinLimitAsync(value, stream, (options ?? new PdfOdtExportOptions()).MaxOutputBytes, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: converted.Report.Diagnostics);
    }

    internal static PdfOdtConversionResult ConvertToOdtWithEvidence(this PdfCore.PdfDocumentReadResult source, PdfOdtExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdtExportOptions effective = PdfOdtExportOptions.CreateEffective(options);
        return ConvertOdtCore(source, effective.PdfWordOptions, effective.OpenDocumentOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Odt document from a logical PDF model.</summary>
    public static OdtDocument ToOdt(this PdfCore.PdfDocumentReadResult source, PdfOdtExportOptions? options = null,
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
    public static async Task<OfficeConversionResult<OdtDocument>> ToOdtAsync(this PdfCore.PdfDocumentReadResult source,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdtExportOptions()).Clone();
        return await Task.Run(() => {
            OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdtDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Odt file from a logical PDF model.</summary>
    public static OfficeConversionReport SaveAsOdt(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        string written = fullPath;
        // The file is built in memory first so FileConflict decides what happens to an existing file.
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => {
            using var staged = new MemoryStream();
            value.Save(staged, cancellationToken: cancellationToken);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytes(fullPath, staged.ToArray(), conflict);
        });
        return new OfficeConversionReport("Pdf", "Odt", written, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odt document from a logical PDF model into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsOdt(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdtDocument value = source.ToOdt(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => SaveWithinLimit(value, stream, (options ?? new PdfOdtExportOptions()).MaxOutputBytes, cancellationToken));
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odt file from a logical PDF model.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdtExportOptions settings = options ?? new PdfOdtExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        string written = fullPath;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report, async () => {
            using var staged = new MemoryStream();
            await value.SaveAsync(staged, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = await global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytesAsync(fullPath, staged.ToArray(), conflict, cancellationToken).ConfigureAwait(false);
        }).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", written, 0, timer.Elapsed, converted.Report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odt document from a logical PDF model into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdtAsync(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdtExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdtDocument> converted = await source.ToOdtAsync(options, cancellationToken).ConfigureAwait(false);
        using OdtDocument value = converted.Value;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report,
            () => SaveWithinLimitAsync(value, stream, (options ?? new PdfOdtExportOptions()).MaxOutputBytes, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odt", elapsed: timer.Elapsed, diagnostics: converted.Report.Diagnostics);
    }

    // The OpenDocument file is built in memory, so nothing reaches the destination when it is larger than MaxOutputBytes.
    private static void EnsureWithinOutputLimit(MemoryStream staged, long maxOutputBytes) {
        if (staged.Length > maxOutputBytes)
            throw new IOException("The Odt output is " + staged.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " bytes, more than MaxOutputBytes (" + maxOutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.");
    }

    private static void SaveWithinLimit(OdtDocument value, Stream stream, long maxOutputBytes, CancellationToken cancellationToken) {
        using var staged = new MemoryStream();
        value.Save(staged, cancellationToken: cancellationToken);
        EnsureWithinOutputLimit(staged, maxOutputBytes);
        staged.Position = 0;
        global::OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAll(stream, staged, cancellationToken);
    }

    private static async Task SaveWithinLimitAsync(OdtDocument value, Stream stream, long maxOutputBytes, CancellationToken cancellationToken) {
        using var staged = new MemoryStream();
        await value.SaveAsync(staged, cancellationToken: cancellationToken).ConfigureAwait(false);
        EnsureWithinOutputLimit(staged, maxOutputBytes);
        staged.Position = 0;
        await global::OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAllAsync(stream, staged, cancellationToken).ConfigureAwait(false);
    }
}
