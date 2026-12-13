namespace OfficeIMO.Reporting.Word;

/// <summary>Saves reports as editable Word documents.</summary>
public static class ReportWordExtensions {
    /// <summary>Saves the report as an editable Word document.</summary>
    /// <param name="report">The loaded report.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="ReportDocument.WithData"/> or saved in the report.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and every difference from the report's layout.</returns>
    /// <remarks>Paragraphs and tables reflow in the document instead of keeping their page positions. Content the document cannot hold is listed in the returned report.</remarks>
    public static OfficeConversionReport SaveAsWord(this ReportDocument report, string path, ReportData? data = null,
        ReportWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportWordExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, path, data, effective, ReportOutputs.Word, "Word", ReportDocxWriter.Write, cancellationToken);
    }

    /// <summary>Writes the report as an editable Word document to a stream and leaves the stream open.</summary>
    /// <remarks>Paragraphs and tables reflow in the document instead of keeping their page positions. Content the document cannot hold is listed in the returned report.</remarks>
    public static OfficeConversionReport SaveAsWord(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportWordExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, destination, data, effective, ReportOutputs.Word, "Word", ReportDocxWriter.Write, cancellationToken);
    }

    /// <summary>Asynchronously saves the report as an editable Word document.</summary>
    public static Task<OfficeConversionReport> SaveAsWordAsync(this ReportDocument report, string path, ReportData? data = null,
        ReportWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportWordExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, path, data, effective, ReportOutputs.Word, "Word", ReportDocxWriter.Write, cancellationToken);
    }

    /// <summary>Asynchronously writes the report as an editable Word document to a stream and leaves the stream open.</summary>
    public static Task<OfficeConversionReport> SaveAsWordAsync(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportWordExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportWordExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, destination, data, effective, ReportOutputs.Word, "Word", ReportDocxWriter.Write, cancellationToken);
    }
}
