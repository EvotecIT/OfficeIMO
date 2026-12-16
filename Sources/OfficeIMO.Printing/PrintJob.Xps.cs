using OfficeIMO.Pdf;
using OfficeIMO.Xps;

namespace OfficeIMO.Printing;

public sealed partial class PrintJob {
    // All conversion completes before opening a queue job. GDI handles jobs with no vector pages.
    internal byte[]? ComposeXps(double dpi, CancellationToken token) {
        if (ContentKind != PrintContentKind.Vector || Plan.ColorMode == PrintColorMode.Grayscale) return null;
        var source = PdfReadDocument.OpenOwned(_content, null, token);
        var package = XpsDocument.Create(new XpsCreateOptions { Format = XpsFormat.Xps });
        int vectors = 0;
        long used = 0;
        foreach (var sheet in Plan.Sheets) {
            token.ThrowIfCancellationRequested();
            double width = sheet.PaperSize.Width.ToPoints(), height = sheet.PaperSize.Height.ToPoints();
            var page = package.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height)));
            bool degraded = false;
            var drawing = source.Pages[sheet.SheetNumber - 1].ToDrawing(token, maximumFunctionPixels: MaxPixelsPerImage,
                reportRenderDegradations: issues => degraded |= issues.Count > 0, printing: true);
            drawing.SvgTextAsPaths = true;
            if (!degraded && page.TryDraw(drawing, MaxContentBytes - used, MaxPixelsPerImage, token)) {
                vectors++;
                used += page.GetMarkup().ToString().Length * 2L;
            } else {
                double render = PdfPrintRaster.ResolveDpi(dpi, dpi, width, height, MaxPixelsPerImage);
                byte[] png = RenderSheet(sheet.SheetNumber, render, token).ToBytes();
                used += png.Length;
                if (used > MaxContentBytes) return null;
                page.AddImage(png, OfficeLength.Zero, OfficeLength.Zero, page.Width, page.Height);
            }
            if (used > MaxContentBytes) return null;
        }
        if (vectors == 0) return null;
        byte[] bytes = package.ToBytes(cancellationToken: token);
        return bytes.LongLength <= MaxContentBytes ? bytes : null;
    }
}
