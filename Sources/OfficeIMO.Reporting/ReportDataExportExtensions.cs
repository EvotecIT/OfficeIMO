using OfficeIMO.Reporting.Data;

namespace OfficeIMO.Reporting;

/// <summary>Saves the evaluated rows, groups and summaries of a report as JSON or XML.</summary>
public static class ReportDataExportExtensions {
    /// <summary>Saves the report data as UTF-8 JSON.</summary>
    /// <param name="report">The loaded report.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="ReportDocument.WithData"/> or saved in the report.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and every difference from the report's layout.</returns>
    /// <remarks>Each dataset lists its field types, rows, groups and summaries.</remarks>
    public static OfficeConversionReport SaveAsJson(this ReportDocument report, string path, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, path, data, effective, ReportOutputs.Json, "JSON", WriteJson, cancellationToken);
    }

    /// <summary>Writes the report data as UTF-8 JSON to a stream and leaves the stream open.</summary>
    /// <remarks>Each dataset lists its field types, rows, groups and summaries.</remarks>
    public static OfficeConversionReport SaveAsJson(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, destination, data, effective, ReportOutputs.Json, "JSON", WriteJson, cancellationToken);
    }

    /// <summary>Asynchronously saves the report data as UTF-8 JSON.</summary>
    public static Task<OfficeConversionReport> SaveAsJsonAsync(this ReportDocument report, string path, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, path, data, effective, ReportOutputs.Json, "JSON", WriteJson, cancellationToken);
    }

    /// <summary>Asynchronously writes the report data as UTF-8 JSON to a stream and leaves the stream open.</summary>
    public static Task<OfficeConversionReport> SaveAsJsonAsync(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, destination, data, effective, ReportOutputs.Json, "JSON", WriteJson, cancellationToken);
    }

    /// <summary>Saves the report data as UTF-8 XML.</summary>
    /// <param name="report">The loaded report.</param>
    /// <param name="path">The file to write. An existing file stays untouched when the export fails.</param>
    /// <param name="data">The rows and parameter values, or null to use the ones attached by <see cref="ReportDocument.WithData"/> or saved in the report.</param>
    /// <param name="options">Output settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <returns>What was written and every difference from the report's layout.</returns>
    /// <remarks>Each dataset lists its field types, rows, groups and summaries.</remarks>
    public static OfficeConversionReport SaveAsXml(this ReportDocument report, string path, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, path, data, effective, ReportOutputs.Xml, "XML", WriteXml, cancellationToken);
    }

    /// <summary>Writes the report data as UTF-8 XML to a stream and leaves the stream open.</summary>
    /// <remarks>Each dataset lists its field types, rows, groups and summaries.</remarks>
    public static OfficeConversionReport SaveAsXml(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.Save(report, destination, data, effective, ReportOutputs.Xml, "XML", WriteXml, cancellationToken);
    }

    /// <summary>Asynchronously saves the report data as UTF-8 XML.</summary>
    public static Task<OfficeConversionReport> SaveAsXmlAsync(this ReportDocument report, string path, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, path, data, effective, ReportOutputs.Xml, "XML", WriteXml, cancellationToken);
    }

    /// <summary>Asynchronously writes the report data as UTF-8 XML to a stream and leaves the stream open.</summary>
    public static Task<OfficeConversionReport> SaveAsXmlAsync(this ReportDocument report, Stream destination, ReportData? data = null,
        ReportDataExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = ReportDataExportOptions.CreateEffective(options);
        return ReportExporter.SaveAsync(report, destination, data, effective, ReportOutputs.Xml, "XML", WriteXml, cancellationToken);
    }

    internal static ReportWritten WriteJson(ReportResult report, Stream destination, CancellationToken token) {
        var datasets = ReportDataTable.From(report).ToArray();
        ReportDataJsonWriter.Write(destination, datasets, token);
        return new ReportWritten(datasets.Length);
    }

    internal static ReportWritten WriteXml(ReportResult report, Stream destination, CancellationToken token) {
        var datasets = ReportDataTable.From(report).ToArray();
        ReportDataXmlWriter.Write(destination, datasets, token);
        return new ReportWritten(datasets.Length);
    }
}
