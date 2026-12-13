using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;

namespace OfficeIMO.Pdf.Excel;

public static partial class PdfExcelTableConverterExtensions {
    /// <summary>Reconstructs an Excel document from the source PDF.</summary>
    public static ExcelDocument ToExcel(this PdfDocument document, PdfExcelExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToExcel(options, out report, cancellationToken));

    /// <summary>Reconstructs an Excel document and returns its fidelity report.</summary>
    internal static ExcelDocument ToExcel(this PdfDocument document, PdfExcelExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        Convert(document, PdfExcelExportOptions.CreateEffective(options), out report, cancellationToken);

    /// <summary>Asynchronously reconstructs Excel content and returns the model with its report.</summary>
    public static async Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this PdfDocument document,
        PdfExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfExcelExportOptions effective = PdfExcelExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            ExcelDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<ExcelDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Reconstructs and saves an Excel file, reporting any fidelity loss.</summary>
    public static OfficeConversionReport SaveAsExcel(this PdfDocument document, string path,
        PdfExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        PdfExcelExportOptions effective = PdfExcelExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using ExcelDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeConversionFailures.Run(report, () => OfficeBoundedDocumentSave.ToStagedPath(path, staged => value.Save(staged), effective, cancellationToken));
        return new OfficeConversionReport("Pdf", "Excel", Path.GetFullPath(path),
            report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Reconstructs Excel content into a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsExcel(this PdfDocument document, Stream stream,
        PdfExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfExcelExportOptions effective = PdfExcelExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using ExcelDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeConversionFailures.Run(report, () => OfficeBoundedDocumentSave.ToStream(stream, buffer => value.Save(buffer), effective, cancellationToken));
        return new OfficeConversionReport("Pdf", "Excel", itemsWritten: report.ItemsWritten,
            elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs and writes an Excel file.</summary>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this PdfDocument document, string path,
        PdfExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        ExcelDocument.RequireDestination(path);
        PdfExcelExportOptions effective = PdfExcelExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using ExcelDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeBoundedDocumentSave.ToStagedPathAsync(path, staged => value.SaveAsync(staged, cancellationToken: cancellationToken), effective, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Excel", Path.GetFullPath(path),
            report.ItemsWritten, timer.Elapsed, report.Diagnostics);
    }

    /// <summary>Asynchronously reconstructs Excel content into a caller-owned stream.</summary>
    public static async Task<OfficeConversionReport> SaveAsExcelAsync(this PdfDocument document, Stream stream,
        PdfExcelExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfExcelExportOptions effective = PdfExcelExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        using ExcelDocument value = Convert(document, effective, out OfficeConversionReport report, cancellationToken);
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeBoundedDocumentSave.ToStreamAsync(stream, buffer => value.Save(buffer), effective, cancellationToken)).ConfigureAwait(false);
        return new OfficeConversionReport("Pdf", "Excel", itemsWritten: report.ItemsWritten,
            elapsed: timer.Elapsed, diagnostics: report.Diagnostics);
    }

    private static ExcelDocument Convert(PdfDocument document, PdfExcelExportOptions effective,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        PdfExcelTableImportResult result = document.ConvertToExcelWithEvidence(effective, cancellationToken);
        report = PdfConversionEvidence.CreateReport("Pdf", new[] { result.Report },
            elapsed: timer.Elapsed, itemsWritten: result.Value.Sheets.Count, target: "Excel");
        try {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return result.Value;
        } catch { result.Value.Dispose(); throw; }
    }
}
