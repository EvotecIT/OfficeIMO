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
    /// <exception cref="NotSupportedException">The SVG options include a raster logo that the drawing importer cannot preserve.</exception>
    public static OfficeDrawing ToOfficeDrawing(this QrCode qrCode, QrSvgRenderOptions? options = null) =>
        ToOfficeDrawing(qrCode, out _, options);

    /// <summary>Renders a QR code and imports it while reporting SVG features that required fallback.</summary>
    /// <exception cref="NotSupportedException">The SVG options include a raster logo that the drawing importer cannot preserve.</exception>
    public static OfficeDrawing ToOfficeDrawing(
        this QrCode qrCode,
        out int unsupportedFeatureCount,
        QrSvgRenderOptions? options = null) {
        ArgumentNullException.ThrowIfNull(qrCode);
        QrSvgRenderOptions renderOptions = options ?? new QrSvgRenderOptions();
        if (renderOptions.Logo is not null) {
            throw new NotSupportedException("QR logo images cannot be represented by the OfficeIMO.Drawing SVG importer.");
        }
        BitMatrix modules = qrCode.Modules;
        string svg = SvgQrRenderer.Render(modules, renderOptions);
        int elementsPerCell = renderOptions.ModuleShape == global::CodeGlyphX.Rendering.QrModuleShape.DotGrid ? 4 : 1;
        return ReadSvg(svg, ResolveMaximumElements(modules, elementsPerCell), out unsupportedFeatureCount);
    }

    /// <summary>Renders a generic matrix symbol and imports it as an OfficeIMO drawing.</summary>
    public static OfficeDrawing ToOfficeDrawing(this BitMatrix modules, MatrixSvgRenderOptions? options = null) =>
        ToOfficeDrawing(modules, out _, options);

    /// <summary>Renders a generic matrix symbol and imports it while reporting SVG features that required fallback.</summary>
    public static OfficeDrawing ToOfficeDrawing(
        this BitMatrix modules,
        out int unsupportedFeatureCount,
        MatrixSvgRenderOptions? options = null) {
        ArgumentNullException.ThrowIfNull(modules);
        string svg = MatrixSvgRenderer.Render(modules, options ?? new MatrixSvgRenderOptions());
        return ReadSvg(svg, ResolveMaximumElements(modules, elementsPerCell: 1), out unsupportedFeatureCount);
    }

    /// <summary>Renders a linear barcode and imports it as an OfficeIMO drawing.</summary>
    public static OfficeDrawing ToOfficeDrawing(this Barcode1D barcode, BarcodeSvgRenderOptions? options = null) =>
        ToOfficeDrawing(barcode, out _, options);

    /// <summary>Renders a linear barcode and imports it while reporting SVG features that required fallback.</summary>
    public static OfficeDrawing ToOfficeDrawing(
        this Barcode1D barcode,
        out int unsupportedFeatureCount,
        BarcodeSvgRenderOptions? options = null) {
        ArgumentNullException.ThrowIfNull(barcode);
        string svg = SvgBarcodeRenderer.Render(barcode, options ?? new BarcodeSvgRenderOptions());
        return ReadSvg(svg, ResolveMaximumElements(barcode.Segments.Count), out unsupportedFeatureCount);
    }

    private static int ResolveMaximumElements(BitMatrix modules, int elementsPerCell) {
        return ResolveMaximumElements((long)modules.Width * modules.Height * elementsPerCell);
    }

    // OfficeSvgDrawingReader accepts at most one million geometry commands.
    private const int MaximumGeometryCommands = 1_000_000;

    internal static int ResolveMaximumElements(long symbolElements) {
        long requested = symbolElements + 1024L;
        return (int)Math.Min(
            OfficeSvgDrawingReaderOptions.MaximumAllowedElements,
            Math.Max(OfficeSvgDrawingReaderOptions.DefaultMaximumElements, requested));
    }

    internal static OfficeDrawing ReadSvg(string svg, int maximumElements, out int unsupportedFeatureCount) {
        byte[] bytes = Encoding.UTF8.GetBytes(svg);
        // CodeGlyphX draws module runs and styled module contours as path commands; this trusted output may use the
        // reader's full command budget, while its input size and viewport limits still apply.
        var readerOptions = new OfficeSvgDrawingReaderOptions {
            MaximumElements = maximumElements,
            MaximumGeometryCommands = MaximumGeometryCommands,
            MaximumViewportDimension = OfficeSvgDrawingReaderOptions.MaximumAllowedViewportDimension
        };
        if (!OfficeSvgDrawingReader.TryRead(bytes, readerOptions, out OfficeDrawing? drawing, out unsupportedFeatureCount) || drawing is null) {
            throw new InvalidOperationException("CodeGlyphX produced SVG that OfficeIMO.Drawing could not read.");
        }
        return drawing;
    }
}
