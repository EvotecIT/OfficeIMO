using OfficeIMO.Core.Internal;
using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.DjVu;

public sealed partial class DjVuPage {
    /// <summary>Encodes the page raster in <see cref="OfficeImageExportOptions.Format"/> through shared image limits and diagnostics.
    /// SVG embeds the raster; it does not trace vectors.</summary>
    public OfficeImageExportResult ToImage(DjVuImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Image(options, "DjVu", () =>
            ToImageCore((options ?? new DjVuImageExportOptions()).CreateEffectiveImageExportOptions<DjVuImageExportOptions>(), cancellationToken));

    internal OfficeImageExportResult ToImageCore(DjVuImageExportOptions settings, CancellationToken cancellationToken) {
        // Page coordinates are native pixels at the page's declared DPI, so Scale 1 still means 96 DPI.
        OfficeImageExportOptions image = settings.SnapshotForUnits(Dpi);
        DjVuRenderOptions native = settings.CreateRenderOptions();
        return OfficeImageExportExecutionScope.Run(image, cancellationToken, token => {
            string source = "DjVu page " + Number;
            DjVuRectangle region = native.Region ?? new DjVuRectangle(0, 0, Width, Height);
            bool rotated = native.Rotation == DjVuImageRotation.Declared && Rotation % 180 != 0;
            int width = rotated ? region.Height : region.Width, height = rotated ? region.Width : region.Height;
            OfficeImageExportFormat rasterFormat = image.Format == OfficeImageExportFormat.Svg ? OfficeImageExportFormat.Png : image.Format;
            var plan = OfficeRasterExportPlanner.Resolve(width, height, rasterFormat, image, source);
            double requestedDpi = Math.Max(1D, Math.Floor(Dpi * plan.Limit.Scale));
            if (requestedDpi > 6000D && requestedDpi != Dpi)
                throw new ArgumentOutOfRangeException(nameof(settings), "The DjVu renderer accepts an output density of at most 6000 DPI.");
            native.Dpi = requestedDpi == Dpi ? null : (int)requestedDpi;
            DjVuRenderResult rendered = Render(native, token);
            OfficeRasterEncodingOptions encoding = plan.CreateEncodingOptions();
            encoding.Resolution = new OfficeImageResolution(rendered.Dpi, rendered.Dpi);
            byte[] bytes = OfficeRasterImageEncoder.Encode(rendered.Image, rasterFormat, encoding, image.MaxOutputBytes, token);
            if (image.Format == OfficeImageExportFormat.Svg) {
                string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"" + rendered.Image.Width.ToString(CultureInfo.InvariantCulture)
                    + "\" height=\"" + rendered.Image.Height.ToString(CultureInfo.InvariantCulture) + "\"><image width=\"100%\" height=\"100%\" href=\"data:image/png;base64,"
                    + Convert.ToBase64String(bytes) + "\"/></svg>";
                if (Encoding.UTF8.GetByteCount(svg) > image.MaxOutputBytes) throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("SVG output exceeds the configured encoded byte limit.", image.MaxOutputBytes);
                bytes = Encoding.UTF8.GetBytes(svg);
            }
            var diagnostics = plan.Diagnostic == null ? Array.Empty<OfficeImageExportDiagnostic>() : new[] { plan.Diagnostic };
            var result = new OfficeImageExportResult(image.Format, rendered.Image.Width, rendered.Image.Height, bytes,
                "Page " + Number, source, diagnostics);
            return image.EnsureAccepted(OfficeImageExportEvidence.AttachSourceReport(result, rendered));
        });
    }
}
