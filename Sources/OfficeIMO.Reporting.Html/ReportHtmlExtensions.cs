namespace OfficeIMO.Reporting.Html;

/// <summary>Saves reports as HTML.</summary>
public static class ReportHtmlExtensions {
    /// <summary>Saves the report as one self-contained HTML file.</summary>
    /// <param name="report">The loaded report.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="ReportDocument.WithData"/> or saved in the report.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and every difference from the report's layout.</returns>
    /// <remarks>Pictures and styles are embedded. <see cref="ReportHtmlExportOptions.Layout"/> picks printed pages or a reading view.</remarks>
    public static OfficeConversionReport SaveAsHtml(this ReportDocument report, string path, ReportData? data = null,
        ReportHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportHtmlExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, path, data, effective, OutputFor(effective), "HTML", WriterFor(effective), cancellationToken);
    }

    /// <summary>Writes the report as one self-contained HTML file to a stream and leaves the stream open.</summary>
    /// <remarks>Pictures and styles are embedded. <see cref="ReportHtmlExportOptions.Layout"/> picks printed pages or a reading view.</remarks>
    public static OfficeConversionReport SaveAsHtml(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportHtmlExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, destination, data, effective, OutputFor(effective), "HTML", WriterFor(effective), cancellationToken);
    }

    /// <summary>Asynchronously saves the report as one self-contained HTML file.</summary>
    public static Task<OfficeConversionReport> SaveAsHtmlAsync(this ReportDocument report, string path, ReportData? data = null,
        ReportHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportHtmlExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, path, data, effective, OutputFor(effective), "HTML", WriterFor(effective), cancellationToken);
    }

    /// <summary>Asynchronously writes the report as one self-contained HTML file to a stream and leaves the stream open.</summary>
    public static Task<OfficeConversionReport> SaveAsHtmlAsync(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportHtmlExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, destination, data, effective, OutputFor(effective), "HTML", WriterFor(effective), cancellationToken);
    }

    private static ReportOutputs OutputFor(ReportHtmlExportOptions options) =>
        options.Layout == ReportHtmlLayout.Pages ? ReportOutputs.HtmlPages : ReportOutputs.HtmlResponsive;

    private static Func<ReportResult, Stream, CancellationToken, ReportWritten> WriterFor(ReportHtmlExportOptions options) =>
        options.Layout == ReportHtmlLayout.Pages ? ReportFixedHtmlWriter.Write : ReportFlowHtmlWriter.Write;
}
