using System.Globalization;
using System.Xml;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

internal static class ReportFixedDrawing {
    internal static IReadOnlyList<OfficeImageExportResult> RenderPages(IReadOnlyList<ReportPage> pages,
        OfficeImageExportOptions options, CancellationToken token) =>
        OfficeImageExportAdapter.CreateOperation(pages, options, (page, number, effective, cancellation) =>
            page.FixedDrawing!.ToImage(effective, cancellation)
                .WithIdentity("Page " + number.ToString(CultureInfo.InvariantCulture), "Report")).Export(token);

    internal static string ToSvg(OfficeDrawing drawing, int pageNumber, string prefix, CancellationToken token) {
        ValidateDrawing(drawing, "Page " + pageNumber.ToString(CultureInfo.InvariantCulture), token);
        return OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point, null, prefix, token);
    }

    // Access places text inside clipped child drawings. Validate before the
    // SVG encoder discards characters that XML cannot represent.
    private static void ValidateDrawing(OfficeDrawing drawing, string location, CancellationToken token) {
        foreach (var element in drawing.Elements) {
            token.ThrowIfCancellationRequested();
            if (element is OfficeDrawingGroup group) {
                ValidateDrawing(group.InnerDrawing, location, token);
            } else if (element is OfficeDrawingText text) {
                ValidateText(text.Text, location);
                ValidateText(text.Font.FamilyName, location);
            }
        }
    }

    internal static void ValidateText(string? text, string location) {
        if (text is null) return;
        try {
            XmlConvert.VerifyXmlChars(text);
        } catch (XmlException ex) {
            throw new ReportException("REPORT_FIXED_HTML_TEXT", location, "The report contains text that cannot be represented in HTML.", ex);
        }
    }
}
