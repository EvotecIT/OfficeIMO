using System.Text;
using OfficeIMO.Drawing;
using global::CodeGlyphX;
using global::CodeGlyphX.Rendering.Svg;

namespace OfficeIMO.CodeGlyphX;

/// <summary>
/// Converts typed CodeGlyphX symbols to OfficeIMO.Drawing scenes through the neutral SVG boundary.
/// </summary>
public static class CodeGlyphDrawingExtensions {
    /// <summary>Renders a QR code and imports it as an OfficeIMO drawing.</summary>
    /// <exception cref="NotSupportedException">The SVG options include a raster logo, or another feature, that the drawing importer cannot preserve.</exception>
    public static OfficeDrawing ToDrawing(this QrCode qrCode, QrSvgRenderOptions? renderOptions = null) {
        ArgumentNullException.ThrowIfNull(qrCode);
        QrSvgRenderOptions options = renderOptions ?? new QrSvgRenderOptions();
        if (options.Logo is not null) {
            throw new NotSupportedException("QR logo images cannot be represented by the OfficeIMO.Drawing SVG importer.");
        }
        BitMatrix modules = qrCode.Modules;
        string svg = SvgQrRenderer.Render(modules, options);
        int elementsPerCell = options.ModuleShape == global::CodeGlyphX.Rendering.QrModuleShape.DotGrid ? 4 : 1;
        return ReadCompleteSvg(svg, ResolveMaximumElements(modules, elementsPerCell));
    }

    /// <summary>Renders a generic matrix symbol and imports it as an OfficeIMO drawing.</summary>
    /// <exception cref="NotSupportedException">The SVG options use a feature that the drawing importer cannot preserve.</exception>
    public static OfficeDrawing ToDrawing(this BitMatrix modules, MatrixSvgRenderOptions? renderOptions = null) {
        ArgumentNullException.ThrowIfNull(modules);
        string svg = MatrixSvgRenderer.Render(modules, renderOptions ?? new MatrixSvgRenderOptions());
        return ReadCompleteSvg(svg, ResolveMaximumElements(modules, elementsPerCell: 1));
    }

    /// <summary>Renders a linear barcode and imports it as an OfficeIMO drawing.</summary>
    /// <exception cref="NotSupportedException">The SVG options use a feature that the drawing importer cannot preserve.</exception>
    public static OfficeDrawing ToDrawing(this Barcode1D barcode, BarcodeSvgRenderOptions? renderOptions = null) {
        ArgumentNullException.ThrowIfNull(barcode);
        string svg = SvgBarcodeRenderer.Render(barcode, renderOptions ?? new BarcodeSvgRenderOptions());
        return ReadCompleteSvg(svg, ResolveMaximumElements(barcode.Segments.Count));
    }

    private static int ResolveMaximumElements(BitMatrix modules, int elementsPerCell) {
        return ResolveMaximumElements((long)modules.Width * modules.Height * elementsPerCell);
    }

    // OfficeSvgDrawingReader accepts at most one million geometry commands.
    private const int MaxGeometryCommands = 1_000_000;

    internal static int ResolveMaximumElements(long symbolElements) {
        long requested = symbolElements + 1024L;
        return (int)Math.Min(
            OfficeSvgDrawingReaderOptions.MaxAllowedElements,
            Math.Max(OfficeSvgDrawingReaderOptions.DefaultMaxElements, requested));
    }

    // A drawing that would silently leave part of the symbol out is refused; a partial symbol may not scan.
    internal static OfficeDrawing ReadCompleteSvg(string svg, int maximumElements) {
        OfficeDrawing drawing = ReadSvg(svg, maximumElements, out int unsupportedFeatureCount);
        if (unsupportedFeatureCount != 0)
            throw new NotSupportedException("The code appearance uses SVG features that cannot be kept as vector drawing content.");
        return drawing;
    }

    internal static OfficeDrawing ReadSvg(string svg, int maximumElements, out int unsupportedFeatureCount) {
        byte[] bytes = Encoding.UTF8.GetBytes(svg);
        // CodeGlyphX draws module runs and styled module contours as path commands; this trusted output may use the
        // reader's full command budget, while its input size and viewport limits still apply.
        var readerOptions = new OfficeSvgDrawingReaderOptions {
            MaxElements = maximumElements,
            MaxGeometryCommands = MaxGeometryCommands,
            MaxViewportDimension = OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension
        };
        if (!OfficeSvgDrawingReader.TryRead(bytes, readerOptions, out OfficeDrawing? drawing, out unsupportedFeatureCount) || drawing is null) {
            throw new InvalidOperationException("CodeGlyphX produced SVG that OfficeIMO.Drawing could not read.");
        }
        return drawing;
    }
}
