using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Csv;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Rtf;
using OfficeIMO.Reporting.Word;

namespace OfficeIMO.Workflows;

/// <summary>Exports local RPT, RDL and RDLC files with supplied or saved rows. Never runs a query or connects to a server.</summary>
public static class OfficeReportExport {
    /// <summary>Gets the output file extensions, without a leading dot.</summary>
    public static IReadOnlyList<string> OutputFormats { get; } = new[] { "pdf", "xlsx", "docx", "html", "rtf", "csv", "json", "xml" };

    /// <summary>Whether the destination has a supported extension.</summary>
    public static bool SupportsOutput(string path) => OutputFormats.Contains(FormatOf(path), StringComparer.Ordinal);

    /// <summary>Loads a report, attaches its data and writes the format selected by the destination extension.</summary>
    public static Task<OfficeConversionReport> ExportAsync(string reportPath, string destination, OfficeReportExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (!SupportsOutput(destination)) throw UnsupportedOutput();
        options = OfficeReportExportOptions.CreateEffective(options);
        ProtectInput(reportPath, destination);
        return SaveAsync(Load(reportPath, options, cancellationToken), destination, options, cancellationToken);
    }

    /// <summary>Loads a report and attaches its rows and parameter values, for a preview or for several exports.</summary>
    public static ReportDocument Load(string reportPath, OfficeReportExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = OfficeReportExportOptions.CreateEffective(options);
        if (options.DataPath != null && options.Data != null)
            throw new ArgumentException("Use either a data file or rows, not both.", nameof(options));
        if (!OfficeReportInspection.Supports(reportPath)) throw new NotSupportedException("Expected an RPT, RDL or RDLC file.");
        bool crystal = OfficeReportInspection.IsCrystal(reportPath);
        if (!crystal && (options.Crystal.UseSavedData || options.Crystal.FormatKey != null))
            throw new ArgumentException("Saved data and the format key apply to Crystal reports only.", nameof(options));
        if (options.Crystal.UseSavedData && (options.DataPath != null || options.Data != null))
            throw new ArgumentException("Use either the saved data or your own rows, not both.", nameof(options));

        var report = crystal ? CrystalReport.Load(reportPath, options.Crystal, cancellationToken)
            : RdlReport.Load(reportPath, options.UseUntrustedLimits ? RdlReportLoadOptions.UntrustedDefaults : null, cancellationToken);
        return report.WithData(OfficeReportInput.Read(report, options, cancellationToken));
    }

    /// <summary>Saves a loaded report in the format selected by the destination extension.</summary>
    public static async Task<OfficeConversionReport> SaveAsync(ReportDocument report, string destination, OfficeReportExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        options = OfficeReportExportOptions.CreateEffective(options);
        if (!SupportsOutput(destination)) throw UnsupportedOutput();
        ProtectInput(options.DataPath, destination);
        string path = Path.GetFullPath(destination);
        cancellationToken.ThrowIfCancellationRequested();
        if (options.FileConflict == OfficeFileConflictPolicy.Fail && File.Exists(path))
            throw new IOException("The report destination already exists.");
        if (options.PublicationGuard != null && options.FileConflict != OfficeFileConflictPolicy.Rename &&
            !await options.PublicationGuard.CanPublishAsync(path, false, cancellationToken).ConfigureAwait(false))
            throw new UnauthorizedAccessException("Report publication was denied.");

        string temporary = Path.Combine(Path.GetDirectoryName(path)!, Path.GetRandomFileName());
        try {
            var conversion = await WriteAsync(report, temporary, FormatOf(path), options, cancellationToken).ConfigureAwait(false);
            string published = await OfficeFilePublisher.PublishAsync(temporary, path, options.FileConflict, options.PublicationGuard,
                cancellationToken).ConfigureAwait(false);
            options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: published,
                completedBytes: new FileInfo(published).Length));
            return conversion.WithOutputPath(published);
        } finally {
            if (File.Exists(temporary)) File.Delete(temporary);
        }
    }

    private static Task<OfficeConversionReport> WriteAsync(ReportDocument report, string path, string format, OfficeReportExportOptions options,
        CancellationToken token) => format switch {
            "pdf" => report.SaveAsPdfAsync(path, options: Shared(new ReportPdfExportOptions(), options), cancellationToken: token),
            "xlsx" => report.SaveAsExcelAsync(path, options: Shared(new ReportExcelExportOptions { Layout = options.ExcelLayout }, options), cancellationToken: token),
            "docx" => report.SaveAsWordAsync(path, options: Shared(new ReportWordExportOptions(), options), cancellationToken: token),
            "html" => report.SaveAsHtmlAsync(path, options: Shared(new ReportHtmlExportOptions { Layout = options.HtmlLayout }, options), cancellationToken: token),
            "rtf" => report.SaveAsRtfAsync(path, options: Shared(new ReportRtfExportOptions(), options), cancellationToken: token),
            "csv" => report.SaveAsCsvAsync(path, options: Shared(new ReportCsvExportOptions { DatasetName = options.DatasetName }, options), cancellationToken: token),
            "json" => report.SaveAsJsonAsync(path, options: Shared(new ReportDataExportOptions(), options), cancellationToken: token),
            _ => report.SaveAsXmlAsync(path, options: Shared(new ReportDataExportOptions(), options), cancellationToken: token)
        };

    // The format writes a temporary file, so only its rendering step is reported; the published file is reported by SaveAsync.
    private static T Shared<T>(T target, OfficeReportExportOptions source) where T : OfficeOutputOptions {
        target.LossPolicy = source.LossPolicy;
        target.Culture = source.Culture;
        target.MaxOutputBytes = source.MaxOutputBytes;
        target.Progress = source.Progress == null ? null : new RenderingProgress(source.Progress);
        return target;
    }

    private sealed class RenderingProgress(IProgress<OfficeProgress> target) : IProgress<OfficeProgress> {
        public void Report(OfficeProgress value) {
            if (value.Stage == OfficeProgressStage.Rendering) target.Report(value);
        }
    }

    private static void ProtectInput(string? source, string destination) {
        if (source != null && OfficePathIdentity.AreEquivalent(source, destination))
            throw new ArgumentException("The destination is also an input file. Choose another name.", nameof(destination));
    }

    private static string FormatOf(string path) {
        string extension = Path.GetExtension(path).TrimStart('.').ToLowerInvariant();
        return extension == "htm" ? "html" : extension;
    }

    private static NotSupportedException UnsupportedOutput() =>
        new("Choose a destination ending in ." + string.Join(", .", OutputFormats) + ".");
}
