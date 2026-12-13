using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Word;

namespace OfficeIMO.Pdf.Word;

public static partial class PdfWordConverterExtensions {
    /// <summary>Reconstructs a Word document from the source PDF.</summary>
    public static WordDocument ToWord(this PdfDocument document, PdfWordExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToWord(options, out report, cancellationToken));

    /// <summary>Reconstructs a Word document and returns its fidelity report.</summary>
    internal static WordDocument ToWord(this PdfDocument document, PdfWordExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        Convert(document, PdfWordExportOptions.CreateEffective(options), out report, cancellationToken);

    /// <summary>Asynchronously reconstructs Word content and returns the model with its report.</summary>
    public static async Task<OfficeConversionResult<WordDocument>> ToWordAsync(this PdfDocument document,
        PdfWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfWordExportOptions effective = PdfWordExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            WordDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<WordDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves a Word file, reporting any fidelity loss.</summary>
    public static OfficeConversionReport SaveAsWord(this PdfDocument document, string path,
        PdfWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        PdfWordExportOptions effective = PdfWordExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using WordDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeConversionFailures.Run(report, () => OfficeBoundedDocumentSave.ToStagedPath(path, staged => value.Save(staged), effective, cancellationToken));
        return new OfficeConversionReport("Pdf", "Word", Path.GetFullPath(path),
            report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs Word content into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsWord(this PdfDocument document, Stream stream,
        PdfWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfWordExportOptions effective = PdfWordExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using WordDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeConversionFailures.Run(report, () => OfficeBoundedDocumentSave.ToStream(stream, buffer => value.Save(buffer), effective, cancellationToken));
        return new OfficeConversionReport("Pdf", "Word", itemsWritten: report.ItemsWritten,
            elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and writes a Word file.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this PdfDocument document, string path,
        PdfWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        WordDocument.RequireDestination(path);
        PdfWordExportOptions effective = PdfWordExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using WordDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeBoundedDocumentSave.ToStagedPathAsync(path, staged => value.SaveAsync(staged, cancellationToken: cancellationToken), effective, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Word", Path.GetFullPath(path),
            report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs Word content into a caller-owned stream.</summary>
    public static async Task<OfficeConversionReport> SaveAsWordAsync(this PdfDocument document, Stream stream,
        PdfWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfWordExportOptions effective = PdfWordExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using WordDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeBoundedDocumentSave.ToStreamAsync(stream, buffer => value.Save(buffer), effective, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Word", itemsWritten: report.ItemsWritten,
            elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    private static WordDocument Convert(PdfDocument document, PdfWordExportOptions effective,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        PdfWordConversionResult result = document.ConvertToWordWithEvidence(effective, cancellationToken);
        report = PdfConversionEvidence.CreateReport("Pdf", result.Report.Warnings,
            elapsed: timer.Elapsed, itemsWritten: result.Value.Sections.Count, target: "Word");
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }
}
