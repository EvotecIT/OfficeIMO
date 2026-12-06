namespace OfficeIMO.Reporting.Html;

/// <summary>Writes prepared report output as HTML.</summary>
public static partial class ReportHtmlExtensions {
    /// <summary>Writes the prepared pages as fixed-page HTML to a caller-owned stream, leaving it open.</summary>
    /// <remarks>
    /// Each page keeps its printed size. Text is positioned HTML that browsers draw with their own fonts, so line breaks
    /// and glyph widths can differ slightly from PDF. Rules, boxes, frames and shadows are inline SVG; pictures are embedded.
    /// </remarks>
    public static OfficeConversionReport SaveAsFixedHtml(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) =>
        WriteFixedHtml(report, destination, null, cancellationToken);

    /// <summary>Writes fixed-page HTML and replaces the destination only after a successful export.</summary>
    public static OfficeConversionReport SaveAsFixedHtml(this ReportResult report, string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        OfficeConversionReport? conversion = null;
        report.WriteFile(destination, ReportOutputs.FixedHtml,
            stream => conversion = WriteFixedHtml(report, stream, destination, cancellationToken), cancellationToken);
        return conversion!;
    }

    private static OfficeConversionReport WriteFixedHtml(ReportResult report, Stream destination, string? path, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.FixedHtml);
        var timer = System.Diagnostics.Stopwatch.StartNew();
        ReportFixedHtmlWriter.Write(report, destination, token);
        return new OfficeConversionReport("Prepared report", "Fixed HTML", path, report.PageCount, timer.Elapsed);
    }
}
