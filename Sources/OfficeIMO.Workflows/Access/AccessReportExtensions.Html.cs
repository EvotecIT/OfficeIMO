#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Text;
using System.Xml;
using OfficeIMO.Access;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

public static partial class AccessReportExtensions {
    /// <summary>Converts report pages to one self-contained HTML document that keeps each page's size and layout.</summary>
    /// <remarks>Each page is an inline SVG. Text uses the Arial font of the viewer's computer. Printing each page at its own size needs a browser that supports named CSS pages.</remarks>
    public static string ToHtml(this IEnumerable<AccessReportPage> pages, AccessHtmlExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => pages.ToHtml(options, out report, cancellationToken));

    /// <summary>Converts report pages to HTML and returns the conversion report.</summary>
    internal static string ToHtml(this IEnumerable<AccessReportPage> pages, AccessHtmlExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        ComposeHtml(pages, Effective(options), out report, cancellationToken);

    /// <summary>Converts report pages to HTML on the thread pool.</summary>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this IEnumerable<AccessReportPage> pages,
        AccessHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        var settings = Effective(options);
        return OfficeConversionOutput.RunAsync(() =>
            (ComposeHtml(pages, settings, out var report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Saves report pages as a self-contained HTML file.</summary>
    public static OfficeConversionReport SaveAsHtml(this IEnumerable<AccessReportPage> pages, string path,
        AccessHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var settings = Effective(options);
        byte[] html = OfficeConversionOutput.Text(ComposeHtml(pages, settings, out var report, cancellationToken));
        string destination = Path.GetFullPath(path);
        OfficeConversionFailures.Run(report, () => destination = OfficeImageExportPath.CommitAllBytes(destination, html, settings.FileConflict));
        return OfficeConversionOutput.WithPath(report, destination);
    }

    /// <summary>Saves report pages as HTML to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsHtml(this IEnumerable<AccessReportPage> pages, Stream stream,
        AccessHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        string html = ComposeHtml(pages, Effective(options), out var report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, OfficeConversionOutput.Text(html), cancellationToken);
    }

    /// <summary>Asynchronously saves report pages as a self-contained HTML file.</summary>
    public static Task<OfficeConversionReport> SaveAsHtmlAsync(this IEnumerable<AccessReportPage> pages, string path,
        AccessHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = options?.Clone();
        return Task.Run(() => pages.SaveAsHtml(path, options, cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves report pages as HTML to a stream, which stays open.</summary>
    public static async Task<OfficeConversionReport> SaveAsHtmlAsync(this IEnumerable<AccessReportPage> pages, Stream stream,
        AccessHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        var converted = await pages.ToHtmlAsync(options, cancellationToken).ConfigureAwait(false);
        return await OfficeConversionOutput.SaveAsync(converted.Report, stream, OfficeConversionOutput.Text(converted.Value),
            cancellationToken).ConfigureAwait(false);
    }

    private static AccessHtmlExportOptions Effective(AccessHtmlExportOptions? options) {
        var settings = options?.Clone() ?? new AccessHtmlExportOptions();
        settings.Validate();
        return settings;
    }

    private static string ComposeHtml(IEnumerable<AccessReportPage> pages, AccessHtmlExportOptions settings,
        out OfficeConversionReport report, CancellationToken cancellationToken) {
        var timer = Stopwatch.StartNew();
        bool hasImages = false;
        var styles = new StringBuilder("body{margin:0}svg{display:block}section{overflow:hidden}section+section{break-before:page}");
        var body = new StringBuilder();
        var diagnostics = new List<OfficeDiagnostic>();
        int index = 0;
        foreach (var drawing in Drawings(pages, null, settings.MaxPages, cancellationToken)) {
            string number = (++index).ToString(CultureInfo.InvariantCulture);
            string name = "access-" + number;
            string width = drawing.Width.ToString(CultureInfo.InvariantCulture) + "pt";
            string height = drawing.Height.ToString(CultureInfo.InvariantCulture) + "pt";
            hasImages |= drawing.Images.Count != 0;
            if (HasUnwritableText(drawing, cancellationToken))
                diagnostics.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.ContentOmitted, OfficeDiagnosticSeverity.Warning,
                    "The page contains characters that HTML cannot represent.", "Page " + number, "Html", OfficeConversionLossKind.Omission));
            styles.Append("@page ").Append(name).Append("{margin:0;size:").Append(width).Append(' ').Append(height)
                .Append("}#").Append(name).Append("{page:").Append(name).Append(";width:").Append(width)
                .Append(";height:").Append(height).Append('}');
            body.Append("<section id=\"").Append(name).Append("\">")
                .Append(OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point, null, name + "-", cancellationToken))
                .Append("</section>");
            if (body.Length > settings.MaxOutputBytes) break;
        }
        var html = new StringBuilder("<!doctype html><html><head><meta charset=\"utf-8\">" +
            "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'");
        if (hasImages) html.Append("; img-src data:");
        html.Append("\"><title>").Append(WebUtility.HtmlEncode(settings.Title)).Append("</title><style>").Append(styles.ToString())
            .Append("</style></head><body>").Append(body.ToString()).Append("</body></html>");
        string text = OfficeOutputBytes.Check(html.ToString(), null, settings);
        report = new OfficeConversionReport("Access", "Html", null, index, timer.Elapsed, diagnostics);
        if (settings.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return text;
    }

    // Access places text inside clipped child drawings. The SVG encoder leaves out
    // characters that XML cannot represent.
    private static bool HasUnwritableText(OfficeDrawing drawing, CancellationToken cancellationToken) {
        foreach (var element in drawing.Elements) {
            cancellationToken.ThrowIfCancellationRequested();
            if (element is OfficeDrawingGroup group ? HasUnwritableText(group.InnerDrawing, cancellationToken)
                : element is OfficeDrawingText text && !IsXmlText(text.Text)) return true;
        }
        return false;
    }

    private static bool IsXmlText(string text) {
        try {
            XmlConvert.VerifyXmlChars(text);
            return true;
        } catch (XmlException) {
            return false;
        }
    }
}
