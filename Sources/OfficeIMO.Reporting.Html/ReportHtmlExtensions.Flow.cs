namespace OfficeIMO.Reporting.Html;

public static partial class ReportHtmlExtensions {
    /// <summary>Writes the responsive reading view to a caller-owned stream and returns its layout diagnostics.</summary>
    /// <remarks>The reading view reflows evaluated content and preserves table structure.</remarks>
    public static OfficeConversionReport SaveAsFlowHtml(this ReportResult report, Stream destination,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.FlowHtml);
        return ReportFlowHtmlWriter.Write(report, destination, null, cancellationToken);
    }

    /// <summary>Writes responsive HTML atomically and returns its layout diagnostics.</summary>
    public static OfficeConversionReport SaveAsFlowHtml(this ReportResult report, string path,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(path);
        string destination = Path.GetFullPath(path);
        OfficeConversionReport? conversion = null;
        report.WriteFile(destination, ReportOutputs.FlowHtml,
            stream => conversion = ReportFlowHtmlWriter.Write(report, stream, destination, cancellationToken), cancellationToken);
        return conversion!;
    }
}
