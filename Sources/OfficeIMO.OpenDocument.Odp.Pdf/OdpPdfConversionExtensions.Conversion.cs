using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using PdfPowerPoint = OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using PowerPointPdf = OfficeIMO.PowerPoint.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Odp.Pdf;

public static partial class OdpPdfConversionExtensions {
    private const string Source = "Odp";

    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this OdpPresentation source, OdpPdfExportOptions? options,
        CancellationToken cancellationToken) {
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        return ConvertToPdfCore(source, effective.ConversionOptions, effective.PowerPointPdfOptions, cancellationToken);
    }

    /// <summary>Converts the OpenDocument presentation to a PDF model.</summary>
    public static PdfDocument ToPdf(this OdpPresentation source, OdpPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the OpenDocument presentation and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this OdpPresentation source, OdpPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts the OpenDocument presentation, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this OdpPresentation source,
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
    public static OfficeConversionReport SaveAsPdf(this OdpPresentation source, string path,
        OdpPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdpPdfExportOptions effective = OdpPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = source.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the OpenDocument presentation as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdpPresentation source, Stream stream,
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
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdpPresentation source, string path,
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
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdpPresentation source, Stream stream,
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
        return ConvertOdpCore(source, effective.PdfPowerPointOptions, effective.OpenDocumentOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Odp document from an opened PDF.</summary>
    public static OdpPresentation ToOdp(this PdfCore.PdfDocument source, PdfOdpExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOdp(options, out report, cancellationToken));

    /// <summary>Reconstructs an Odp document from an opened PDF and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdpConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdpPresentation ToOdp(this PdfCore.PdfDocument source, PdfOdpExportOptions? options,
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
    public static async Task<OfficeConversionResult<OdpPresentation>> ToOdpAsync(this PdfCore.PdfDocument source,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdpExportOptions()).Clone();
        return await Task.Run(() => {
            OdpPresentation value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdpPresentation>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Odp file from an opened PDF.</summary>
    public static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocument source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        using OdpPresentation value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        string written = fullPath;
        // The file is built in memory first so FileConflict decides what happens to an existing file.
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => {
            using var staged = new MemoryStream();
            value.Save(staged, cancellationToken: cancellationToken);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytes(fullPath, staged.ToArray(), conflict);
        });
        return new OfficeConversionReport("Pdf", "Odp", written, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odp document from an opened PDF into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocument source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdpPresentation value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => SaveWithinLimit(value, stream, (options ?? new PdfOdpExportOptions()).MaxOutputBytes, cancellationToken));
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odp file from an opened PDF.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocument source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpPresentation> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpPresentation value = converted.Value;
        string written = fullPath;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report, async () => {
            using var staged = new MemoryStream();
            await value.SaveAsync(staged, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = await global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytesAsync(fullPath, staged.ToArray(), conflict, cancellationToken).ConfigureAwait(false);
        }).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", written, 0, timer.Elapsed, converted.Report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odp document from an opened PDF into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocument source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpPresentation> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpPresentation value = converted.Value;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report,
            () => SaveWithinLimitAsync(value, stream, (options ?? new PdfOdpExportOptions()).MaxOutputBytes, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: converted.Report.Diagnostics);
    }

    internal static PdfOdpConversionResult ConvertToOdpWithEvidence(this PdfCore.PdfDocumentReadResult source, PdfOdpExportOptions? options,
        CancellationToken cancellationToken) {
        PdfOdpExportOptions effective = PdfOdpExportOptions.CreateEffective(options);
        return ConvertOdpCore(source, effective.PdfPowerPointOptions, effective.OpenDocumentOptions, cancellationToken);
    }

    /// <summary>Reconstructs an Odp document from a logical PDF model.</summary>
    public static OdpPresentation ToOdp(this PdfCore.PdfDocumentReadResult source, PdfOdpExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToOdp(options, out report, cancellationToken));

    /// <summary>Reconstructs an Odp document from a logical PDF model and returns the report of both stages.</summary>
    /// <remarks>The report is a <see cref="PdfOdpConversionReport"/> with the PDF and OpenDocument stage reports.</remarks>
    internal static OdpPresentation ToOdp(this PdfCore.PdfDocumentReadResult source, PdfOdpExportOptions? options,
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
    public static async Task<OfficeConversionResult<OdpPresentation>> ToOdpAsync(this PdfCore.PdfDocumentReadResult source,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = (options ?? new PdfOdpExportOptions()).Clone();
        return await Task.Run(() => {
            OdpPresentation value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<OdpPresentation>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Odp file from a logical PDF model.</summary>
    public static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        using OdpPresentation value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        string written = fullPath;
        // The file is built in memory first so FileConflict decides what happens to an existing file.
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => {
            using var staged = new MemoryStream();
            value.Save(staged, cancellationToken: cancellationToken);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytes(fullPath, staged.ToArray(), conflict);
        });
        return new OfficeConversionReport("Pdf", "Odp", written, 0, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs an Odp document from a logical PDF model into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsOdp(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using OdpPresentation value = source.ToOdp(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => SaveWithinLimit(value, stream, (options ?? new PdfOdpExportOptions()).MaxOutputBytes, cancellationToken));
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and saves an Odp file from a logical PDF model.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocumentReadResult source, string path,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfOdpExportOptions settings = options ?? new PdfOdpExportOptions();
        OfficeFileConflictPolicy conflict = settings.FileConflict;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        string fullPath = Path.GetFullPath(path);
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpPresentation> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpPresentation value = converted.Value;
        string written = fullPath;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report, async () => {
            using var staged = new MemoryStream();
            await value.SaveAsync(staged, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsureWithinOutputLimit(staged, settings.MaxOutputBytes);
            written = await global::OfficeIMO.Drawing.OfficeImageExportPath.CommitAllBytesAsync(fullPath, staged.ToArray(), conflict, cancellationToken).ConfigureAwait(false);
        }).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", written, 0, timer.Elapsed, converted.Report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs an Odp document from a logical PDF model into a caller-owned stream.</summary>
    /// <remarks>Reconstruction is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsOdpAsync(this PdfCore.PdfDocumentReadResult source, Stream stream,
        PdfOdpExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        OfficeConversionResult<OdpPresentation> converted = await source.ToOdpAsync(options, cancellationToken).ConfigureAwait(false);
        using OdpPresentation value = converted.Value;
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(converted.Report,
            () => SaveWithinLimitAsync(value, stream, (options ?? new PdfOdpExportOptions()).MaxOutputBytes, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Odp", elapsed: timer.Elapsed, diagnostics: converted.Report.Diagnostics);
    }

    // The OpenDocument file is built in memory, so nothing reaches the destination when it is larger than MaxOutputBytes.
    private static void EnsureWithinOutputLimit(MemoryStream staged, long maxOutputBytes) {
        if (staged.Length > maxOutputBytes)
            throw new IOException("The Odp output is " + staged.Length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " bytes, more than MaxOutputBytes (" + maxOutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.");
    }

    private static void SaveWithinLimit(OdpPresentation value, Stream stream, long maxOutputBytes, CancellationToken cancellationToken) {
        using var staged = new MemoryStream();
        value.Save(staged, cancellationToken: cancellationToken);
        EnsureWithinOutputLimit(staged, maxOutputBytes);
        staged.Position = 0;
        global::OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAll(stream, staged, cancellationToken);
    }

    private static async Task SaveWithinLimitAsync(OdpPresentation value, Stream stream, long maxOutputBytes, CancellationToken cancellationToken) {
        using var staged = new MemoryStream();
        await value.SaveAsync(staged, cancellationToken: cancellationToken).ConfigureAwait(false);
        EnsureWithinOutputLimit(staged, maxOutputBytes);
        staged.Position = 0;
        await global::OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAllAsync(stream, staged, cancellationToken).ConfigureAwait(false);
    }
}
