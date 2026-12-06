using OfficeIMO.Reporting.Data;

namespace OfficeIMO.Reporting;

/// <summary>Writes the typed rows and dataset aggregates from a prepared report.</summary>
public static class ReportDataExtensions {
    /// <summary>Writes evaluated datasets as UTF-8 JSON. The caller retains ownership of the stream.</summary>
    /// <remarks>Each dataset includes its field types, detail rows, and any groups and summaries produced by dataset execution.</remarks>
    public static void SaveAsDataJson(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) =>
        Write(report, destination, ReportOutputs.DataJson, cancellationToken);

    /// <summary>Writes the prepared JSON data and atomically replaces an existing destination on success.</summary>
    public static void SaveAsDataJson(this ReportResult report, string path, CancellationToken cancellationToken = default) =>
        WriteFile(report, path, ReportOutputs.DataJson, cancellationToken);

    /// <summary>Writes evaluated datasets as UTF-8 XML. The caller retains ownership of the stream.</summary>
    /// <remarks>Each dataset includes its field types, detail rows, and any groups and summaries produced by dataset execution.</remarks>
    public static void SaveAsDataXml(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) =>
        Write(report, destination, ReportOutputs.DataXml, cancellationToken);

    /// <summary>Writes the prepared XML data and atomically replaces an existing destination on success.</summary>
    public static void SaveAsDataXml(this ReportResult report, string path, CancellationToken cancellationToken = default) =>
        WriteFile(report, path, ReportOutputs.DataXml, cancellationToken);

    private static void WriteFile(ReportResult report, string path, ReportOutputs output, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        report.WriteFile(path, output, stream => Write(report, stream, output, token), token);
    }

    private static void Write(ReportResult report, Stream destination, ReportOutputs output, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(output);
        token.ThrowIfCancellationRequested();
        var datasets = ReportDataTable.From(report);
        if (output == ReportOutputs.DataJson) {
            ReportDataJsonWriter.Write(destination, datasets, token);
        } else {
            ReportDataXmlWriter.Write(destination, datasets, token);
        }
    }
}
