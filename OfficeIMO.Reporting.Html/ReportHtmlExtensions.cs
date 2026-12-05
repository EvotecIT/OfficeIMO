using System.Globalization;
using System.Net;
using System.Text;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;

namespace OfficeIMO.Reporting.Html;

/// <summary>Writes prepared report output as HTML.</summary>
public static partial class ReportHtmlExtensions {
    /// <summary>Writes fixed-page HTML with self-contained page images to a caller-owned stream.</summary>
    /// <remarks>The image DPI controls the preview resolution. Print dimensions come from the prepared pages.</remarks>
    public static void SaveAsFixedHtml(this ReportResult report, Stream destination, double dpi = 144d,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        var images = ReportPdfExtensions.RenderFixedHtmlPages(report, dpi, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        using var writer = new StreamWriter(destination, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true),
            bufferSize: 4096, leaveOpen: true);

        writer.Write("<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\"><title>Report</title><style>");
        writer.Write("body{margin:0;background:#eee}.report-page{position:relative;margin:1rem auto;background:white}"
            + ".report-page img{display:block;width:100%;height:100%}"
            + ".report-tooltip{position:absolute}"
            + "@media print{body{background:white}.report-page{margin:0;break-after:page}.report-page:last-child{break-after:auto}}");

        var pageSizes = new Dictionary<(double Width, double Height), int>();
        foreach (var page in report.Pages) {
            cancellationToken.ThrowIfCancellationRequested();
            var size = (page.Width, page.Height);
            if (pageSizes.ContainsKey(size)) continue;
            int index = pageSizes.Count + 1;
            pageSizes.Add(size, index);
            writer.Write(FormattableString.Invariant(
                $"@page report-{index}{{size:{size.Width:R}pt {size.Height:R}pt;margin:0}}.report-size-{index}{{page:report-{index};width:{size.Width:R}pt;height:{size.Height:R}pt}}"));
        }
        writer.Write("</style></head><body><main aria-label=\"Paginated report\">");

        for (int i = 0; i < images.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            var page = report.Pages[i];
            string sizeIndex = pageSizes[(page.Width, page.Height)].ToString(CultureInfo.InvariantCulture);
            string pageNumber = (i + 1).ToString(CultureInfo.InvariantCulture);
            writer.Write("<section class=\"report-page report-size-");
            writer.Write(sizeIndex);
            writer.Write("\"><img alt=\"Page ");
            writer.Write(pageNumber);
            writer.Write("\" src=\"data:image/png;base64,");
            writer.Write(Convert.ToBase64String(images[i].Bytes));
            writer.Write("\">");
            foreach (var item in page.Items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (item.Hyperlink is null && item.ToolTip is null) continue;
                var box = item.Rectangle;
                if (item.Hyperlink is { } target) {
                    writer.Write("<a class=\"report-tooltip\" href=\"");
                    writer.Write(WebUtility.HtmlEncode(target));
                    writer.Write("\" aria-label=\"");
                    string label = item is PlacedReportText text ? text.ReadingValue : string.Empty;
                    writer.Write(WebUtility.HtmlEncode(label.Length == 0 ? item.ToolTip ?? target : label));
                    writer.Write("\"");
                } else {
                    writer.Write("<span class=\"report-tooltip\"");
                }
                if (item.ToolTip is { } toolTip) {
                    writer.Write(" title=\"");
                    writer.Write(WebUtility.HtmlEncode(toolTip));
                    writer.Write("\"");
                }
                writer.Write(FormattableString.Invariant(
                    $" style=\"left:{box.Left:R}pt;top:{box.Top:R}pt;width:{box.Width:R}pt;height:{box.Height:R}pt\">"));
                writer.Write(item.Hyperlink is null ? "</span>" : "</a>");
            }
            writer.Write("</section>");
        }
        writer.Write("</main></body></html>");
    }

    /// <summary>Writes fixed-page HTML and replaces the destination only after a successful export.</summary>
    public static void SaveAsFixedHtml(this ReportResult report, string path, double dpi = 144d,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        report.WriteFile(path, ReportOutputs.FixedHtml, stream => report.SaveAsFixedHtml(stream, dpi, cancellationToken), cancellationToken);
    }
}
