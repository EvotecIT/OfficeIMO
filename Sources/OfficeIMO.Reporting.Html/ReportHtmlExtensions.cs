namespace OfficeIMO.Reporting.Html;

/// <summary>Writes prepared report output as HTML.</summary>
public static partial class ReportHtmlExtensions {
    /// <summary>Writes the prepared pages as fixed-page HTML to a caller-owned stream, leaving it open.</summary>
    /// <remarks>
    /// Each page keeps its printed size. Text is positioned HTML that browsers draw with their own fonts, so line breaks
    /// and glyph widths can differ slightly from PDF. Rules, boxes, frames and shadows are inline SVG; pictures are embedded.
    /// </remarks>
    public static void SaveAsFixedHtml(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.FixedHtml);
        ReportFixedHtmlWriter.Write(report, destination, cancellationToken);
    }

    /// <summary>Writes fixed-page HTML and replaces the destination only after a successful export.</summary>
    public static void SaveAsFixedHtml(this ReportResult report, string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        report.WriteFile(path, ReportOutputs.FixedHtml, stream => report.SaveAsFixedHtml(stream, cancellationToken), cancellationToken);
    }
}
