using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Tests;

/// <summary>Renders one page as SVG markup through the public image export, for tests that inspect the drawing.</summary>
internal static class PublisherSvgTestExtensions {
    internal static string ToSvg(this PublisherDocument document, int pageIndex = 0) =>
        System.Text.Encoding.UTF8.GetString(document.ToSvgImage(pageIndex).Bytes);

    /// <summary>The same SVG export for a bare page scene, to compare a publication with its drawing. Page scenes are in
    /// points, so the drawing export scales them to 96 DPI the way Publisher image options do.</summary>
    internal static string ToSvg(this OfficeDrawing drawing) =>
        System.Text.Encoding.UTF8.GetString(drawing.ToImage(new OfficeImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Scale = 96D / 72D
        }).Bytes);

    internal static OfficeImageExportResult ToSvgImage(this PublisherDocument document, int pageIndex, PublisherImageExportOptions? options = null) {
        options ??= new PublisherImageExportOptions();
        options.Format = OfficeImageExportFormat.Svg;
        options.PageSelector = OfficePageSelector.Parse((pageIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
        return Assert.Single(document.ToImages(options));
    }
}
