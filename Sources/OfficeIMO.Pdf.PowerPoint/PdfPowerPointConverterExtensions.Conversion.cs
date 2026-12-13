using System.Diagnostics;
using OfficeIMO.Core.Internal;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    /// <summary>Reconstructs a PowerPoint document from the source PDF.</summary>
    public static PptCore.PowerPointDocument ToPowerPoint(this PdfDocument document, PdfPowerPointExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPowerPoint(options, out report, cancellationToken));

    /// <summary>Reconstructs a PowerPoint document and returns its fidelity report.</summary>
    internal static PptCore.PowerPointDocument ToPowerPoint(this PdfDocument document, PdfPowerPointExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        Convert(document, PdfPowerPointExportOptions.CreateEffective(options), out report, cancellationToken);

    /// <summary>Asynchronously reconstructs PowerPoint content and returns the model with its report.</summary>
    public static async Task<OfficeConversionResult<PptCore.PowerPointDocument>> ToPowerPointAsync(this PdfDocument document,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfPowerPointExportOptions effective = PdfPowerPointExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            PptCore.PowerPointDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PptCore.PowerPointDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves a PowerPoint file, reporting any fidelity loss.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this PdfDocument document, string path,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        PdfPowerPointExportOptions effective = PdfPowerPointExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using PptCore.PowerPointDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeConversionFailures.Run(report, () => OfficeBoundedDocumentSave.ToStagedPath(path, staged => value.Save(staged), effective, cancellationToken));
        return new OfficeConversionReport("Pdf", "PowerPoint", Path.GetFullPath(path),
            report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs PowerPoint content into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this PdfDocument document, Stream stream,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfPowerPointExportOptions effective = PdfPowerPointExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using PptCore.PowerPointDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeConversionFailures.Run(report, () => OfficeBoundedDocumentSave.ToStream(stream, buffer => value.Save(buffer), effective, cancellationToken));
        return new OfficeConversionReport("Pdf", "PowerPoint", itemsWritten: report.ItemsWritten,
            elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and writes a PowerPoint file.</summary>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this PdfDocument document, string path,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PowerPointDocument.RequireDestination(path);
        PdfPowerPointExportOptions effective = PdfPowerPointExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using PptCore.PowerPointDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeBoundedDocumentSave.ToStagedPathAsync(path, staged => value.SaveAsync(staged, cancellationToken: cancellationToken), effective, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "PowerPoint", Path.GetFullPath(path),
            report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs PowerPoint content into a caller-owned stream.</summary>
    public static async Task<OfficeConversionReport> SaveAsPowerPointAsync(this PdfDocument document, Stream stream,
        PdfPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfPowerPointExportOptions effective = PdfPowerPointExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using PptCore.PowerPointDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeBoundedDocumentSave.ToStreamAsync(stream, buffer => value.Save(buffer), effective, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "PowerPoint", itemsWritten: report.ItemsWritten,
            elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    private static PptCore.PowerPointDocument Convert(PdfDocument document, PdfPowerPointExportOptions effective,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        PdfPowerPointConversionResult result = document.ConvertToPowerPointWithEvidence(effective, cancellationToken);
        report = PdfConversionEvidence.CreateReport("Pdf", result.Report.Warnings,
            elapsed: timer.Elapsed, itemsWritten: result.Value.Slides.Count, target: "PowerPoint");
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }
}
