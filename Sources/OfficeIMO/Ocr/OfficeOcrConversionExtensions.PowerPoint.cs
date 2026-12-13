using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.PowerPoint;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf.Ocr;

namespace OfficeIMO;

/// <summary>Converts accepted recognition content through the native reconstruction owners.</summary>
public static partial class OfficeOcrConversionExtensions {
    /// <summary>Reconstructs PowerPoint content from accepted OCR words and detected tables.</summary>
    public static PowerPointDocument ToPowerPoint(this PdfOcrMergeResult source, PdfPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => source.ToPowerPoint(options, out report, cancellationToken));

    /// <summary>Reconstructs PowerPoint content with its completed fidelity report.</summary>
    internal static PowerPointDocument ToPowerPoint(this PdfOcrMergeResult source, PdfPowerPointExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        source.RequireAcceptedOcrContent();
        var timer = Stopwatch.StartNew();
        var converted = source.Document.ConvertToPowerPointWithEvidence(options, cancellationToken);
        PowerPointDocument value = converted.Value;
        try {
            report = PdfConversionEvidence.CreateReport("Pdf", new OfficeConversionReport[] { converted.Report },
                elapsed: timer.Elapsed, itemsWritten: value.Slides.Count, target: "PowerPoint");
            if (options?.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return value;
        } catch { value.Dispose(); throw; }
    }

    /// <summary>Asynchronously reconstructs PowerPoint content and returns the model with its report.</summary>
    public static async Task<OfficeConversionResult<PowerPointDocument>> ToPowerPointAsync(this PdfOcrMergeResult source,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PdfPowerPointExportOptions()).Clone();
        return await Task.Run(() => {
            PowerPointDocument value = source.ToPowerPoint(options, out OfficeConversionReport report, cancellationToken);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PowerPointDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Saves accepted OCR content as PowerPoint, retaining reconstruction findings.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this PdfOcrMergeResult source, string path,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        options = (options ?? new PdfPowerPointExportOptions()).Clone();
        var timer = Stopwatch.StartNew();
        using PowerPointDocument value = source.ToPowerPoint(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToStagedPath(path, staged => value.Save(staged), (options ?? new PdfPowerPointExportOptions()), cancellationToken));
        return new OfficeConversionReport("Pdf", "PowerPoint", Path.GetFullPath(path), report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Writes accepted OCR content as PowerPoint to a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this PdfOcrMergeResult source, Stream stream,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        using PowerPointDocument value = source.ToPowerPoint(options, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        global::OfficeIMO.Core.Internal.OfficeConversionFailures.Run(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToStream(stream, buffer => value.Save(buffer), (options ?? new PdfPowerPointExportOptions()), cancellationToken));
        return new OfficeConversionReport("Pdf", "PowerPoint", itemsWritten: report.ItemsWritten, elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously saves accepted OCR content as PowerPoint.</summary>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this PdfOcrMergeResult source, string path,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        options = (options ?? new PdfPowerPointExportOptions()).Clone();
        var timer = Stopwatch.StartNew();
        using PowerPointDocument value = source.ToPowerPoint(options, out OfficeConversionReport report, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToStagedPathAsync(path, staged => value.SaveAsync(staged, cancellationToken: cancellationToken), (options ?? new PdfPowerPointExportOptions()), cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "PowerPoint", Path.GetFullPath(path), report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously writes accepted OCR content as PowerPoint to a caller-owned stream.</summary>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this PdfOcrMergeResult source, Stream stream,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PdfPowerPointExportOptions()).Clone();
        var timer = Stopwatch.StartNew();
        using PowerPointDocument value = source.ToPowerPoint(options, out OfficeConversionReport report, cancellationToken);
        await global::OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(report, () => global::OfficeIMO.Core.Internal.OfficeBoundedDocumentSave.ToStreamAsync(stream, buffer => value.Save(buffer), (options ?? new PdfPowerPointExportOptions()), cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "PowerPoint", itemsWritten: report.ItemsWritten, elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }
}
