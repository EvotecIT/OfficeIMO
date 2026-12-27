using System.Xml;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static bool TryAddEmbeddedSvgImage(
        XElement element,
        OfficeDrawing drawing,
        in SvgPaintContext style,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        ref int visited,
        ref int pathCommands,
        ref int unsupported) {
        if (style.Opacity <= 0D) return true;
        XAttribute[] hrefAttributes = element.Attributes()
            .Where(attribute => attribute.Name.LocalName.Equals("href", StringComparison.Ordinal))
            .ToArray();
        if (hrefAttributes.Length != 1) return false;
        if (TryDecodeEmbeddedSvgImage(hrefAttributes[0].Value, out byte[] svg)) {
            return TryAddNestedSvgImage(element, svg, drawing, style, references, transform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, ref visited, ref pathCommands, ref unsupported);
        }
        if (!references.TryGetEmbeddedRaster(hrefAttributes[0], out byte[] bytes, out string contentType, out OfficeImageInfo info)) {
            if (!TryDecodeEmbeddedRasterImage(hrefAttributes[0].Value, out bytes, out contentType, out info)
                || !references.TryCacheEmbeddedRaster(hrefAttributes[0], bytes, contentType, info)) return false;
        }
        // Without a size, an image has its own size, and one given side keeps the proportions.
        if (!TryImageLength(element, "width", drawing.Width, out double? authoredWidth)
            || !TryImageLength(element, "height", drawing.Height, out double? authoredHeight)) return false;
        double width = authoredWidth ?? (authoredHeight.HasValue ? authoredHeight.Value * info.Width / info.Height : info.Width);
        double height = authoredHeight ?? (authoredWidth.HasValue ? authoredWidth.Value * info.Height / info.Width : info.Height);
        if (width <= 0D || height <= 0D) return false;

        double x = ReadViewportCoordinate(element, "x", viewX, drawing.Width);
        double y = ReadViewportCoordinate(element, "y", viewY, drawing.Height);
        if (!TryParsePreserveAspectRatio(element.Attribute("preserveAspectRatio")?.Value,
                out SvgAspectAlignment alignment, out bool slice)) return false;
        OfficeImageProjection projection = ResolveSvgImageProjection(
            x, y, width, height, info.Width, info.Height, alignment, slice);
        string? alternativeText = element.Attributes()
            .FirstOrDefault(attribute => attribute.Name.LocalName.Equals("aria-label", StringComparison.OrdinalIgnoreCase))?.Value;

        if (!references.TryChargeEmbeddedImage(Math.Ceiling(width), Math.Ceiling(height),
                info.Width, info.Height, style.Opacity)) return false;

        // Rasterize the image in its own local rectangle, then place/transform it.
        // An intermediate destination-sized surface would clip negative source
        // coordinates before a group or pattern transform brings them into view.
        var imageLayer = new OfficeDrawing(width, height);
        imageLayer.AddImageSharedWithInterpolation(bytes, contentType, projection.Translate(-x, -y), !style.NearestNeighborImages, alternativeText, style.Opacity);
        drawing.AddEffectDrawing(imageLayer, OfficeTransform.Translate(x, y).Then(transform));
        return true;
    }

    private static bool TryDecodeEmbeddedSvgImage(string? href, out byte[] bytes) {
        bytes = Array.Empty<byte>();
        const string Prefix = "data:image/svg+xml";
        if (href == null || href.Length > MaxInputBytes) return false;
        href = href.TrimStart();
        if (!href.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase)) return false;
        int comma = href.IndexOf(',');
        if (comma < Prefix.Length || comma == href.Length - 1) return false;
        try {
            bytes = ContainsBase64DataUriToken(href.Substring(5, comma - 5))
                ? OfficeIMO.Core.Internal.OfficeBase64.FromBase64String(href, comma + 1)
                : System.Text.Encoding.UTF8.GetBytes(Uri.UnescapeDataString(href.Substring(comma + 1)));
            return bytes.Length > 0;
        } catch (FormatException) {
            return false;
        }
    }

    /// <summary>Draws an SVG image inside this document as vectors. It uses up this document's element, path and surface limits.</summary>
    private static bool TryAddNestedSvgImage(
        XElement element,
        byte[] svg,
        OfficeDrawing drawing,
        in SvgPaintContext style,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        ref int visited,
        ref int pathCommands,
        ref int unsupported) {
        const int MaximumImageDepth = 3;
        if (references.ImageDepth >= MaximumImageDepth || visited >= maximumElements || pathCommands >= references.MaxGeometryCommands) return false;
        var options = new OfficeSvgDrawingReaderOptions {
            MaxElements = maximumElements,
            MaxGeometryCommands = references.MaxGeometryCommands,
            MaxViewportDimension = maximumViewportDimension,
            MaxViewportPixels = maximumViewportPixels,
            ForeignObjectRenderer = references.ForeignObjectRenderer,
            FontTextUsageObserver = references.FontTextUsageObserver,
            DefaultFontFamily = references.DefaultFontFamily,
            CancellationToken = references.CancellationToken
        };
        options.Fonts.AddRange(references.CallerFonts);
        if (!TryImageLength(element, "width", drawing.Width, out double? authoredWidth)
            || !TryImageLength(element, "height", drawing.Height, out double? authoredHeight)) return false;
        try {
            // An SVG image without a size of its own fills the image box and aligns itself in it.
            options.OperationSourceCache = new SourceCache();
            XElement source = options.OperationSourceCache.GetRoot(svg);
            bool stretched = element.Attribute("preserveAspectRatio")?.Value.Trim().StartsWith("none", StringComparison.Ordinal) == true;
            if (!stretched && authoredWidth.HasValue && authoredHeight.HasValue && !TrySvgLength(source.Attribute("width")?.Value, out _) && !TrySvgLength(source.Attribute("height")?.Value, out _)) {
                options.ViewportWidth = authoredWidth;
                options.ViewportHeight = authoredHeight;
            }
        } catch (Exception exception) when (exception is XmlException or OfficeLimitExceededException) {
            return false;
        }
        var work = new SvgContainedWork(references, visited, pathCommands);
        bool read = TryReadCore(svg, options, allowUnresolvedViewport: false, out OfficeDrawing? image, out int missing, work);
        visited = Math.Max(visited + 1, work.Visited);
        pathCommands = work.PathCommands;
        if (!read) return false;
        unsupported += missing;

        double width = authoredWidth ?? (authoredHeight.HasValue ? authoredHeight.Value * image!.Width / image.Height : image!.Width);
        double height = authoredHeight ?? (authoredWidth.HasValue ? authoredWidth.Value * image!.Height / image.Width : image!.Height);
        if (!IsSupportedSvgViewport(width, height, maximumViewportDimension, maximumViewportPixels)
            || !TryParsePreserveAspectRatio(element.Attribute("preserveAspectRatio")?.Value, out SvgAspectAlignment alignment, out bool slice)
            || !references.TryChargeNestedViewport(width, height, image!.Width, image.Height)) return false;
        double x = ReadViewportCoordinate(element, "x", viewX, drawing.Width);
        double y = ReadViewportCoordinate(element, "y", viewY, drawing.Height);
        OfficeTransform fit = ResolveViewportTransform(image.Width, image.Height, width, height, alignment, slice);
        var fitted = new OfficeDrawing(width, height);
        fitted.AddEffectDrawing(image, fit, OfficeBlendMode.Normal, null, style.Opacity);
        if (slice) {
            var clipped = new OfficeDrawing(width, height);
            clipped.AddClippedDrawing(fitted, 0D, 0D, OfficeClipPath.Rectangle(width, height));
            fitted = clipped;
        }
        drawing.AddEffectDrawing(fitted, OfficeTransform.Translate(x, y).Then(transform));
        return true;
    }

    private static bool TryImageLength(XElement element, string name, double reference, out double? value) {
        value = null;
        string? text = ReadPresentationProperty(element, name) ?? element.Attribute(name)?.Value;
        if (string.IsNullOrWhiteSpace(text) || text!.Trim().Equals("auto", StringComparison.OrdinalIgnoreCase)) return true;
        if (!TryViewportLength(text, reference, out double length, out _) || length <= 0D) return false;
        value = length;
        return true;
    }

    /// <summary>The work of a document that shows another one as an image, which continues it.</summary>
    private sealed class SvgContainedWork {
        internal SvgContainedWork(SvgElementReferenceRegistry references, int visited, int pathCommands) {
            References = references;
            Visited = visited;
            PathCommands = pathCommands;
        }

        internal SvgElementReferenceRegistry References { get; }
        internal int Visited { get; set; }
        internal int PathCommands { get; set; }
    }

    private static bool TryDecodeEmbeddedRasterImage(
        string? href,
        out byte[] bytes,
        out string contentType,
        out OfficeImageInfo info) {
        bytes = Array.Empty<byte>();
        contentType = string.Empty;
        info = null!;
        if (string.IsNullOrWhiteSpace(href) || !href!.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) return false;
        int comma = href.IndexOf(',');
        if (comma <= 5 || comma == href.Length - 1) return false;
        string metadata = href.Substring(5, comma - 5);
        int separator = metadata.IndexOf(';');
        contentType = (separator < 0 ? metadata : metadata.Substring(0, separator)).Trim();
        if (!contentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase)
            || !ContainsBase64DataUriToken(metadata)) return false;
        try {
            bytes = OfficeIMO.Core.Internal.OfficeBase64.FromBase64String(href, comma + 1);
        } catch (FormatException) {
            return false;
        }
        return OfficeImageReader.TryIdentifyByContent(bytes, null, out info)
            && info.Format != OfficeImageFormat.Svg
            && OfficeRasterGuards.TryEnsurePixelCount(info.Width, info.Height, out _);
    }

    private static OfficeImageProjection ResolveSvgImageProjection(
        double x,
        double y,
        double width,
        double height,
        double intrinsicWidth,
        double intrinsicHeight,
        SvgAspectAlignment alignment,
        bool slice) {
        if (alignment == SvgAspectAlignment.None || intrinsicWidth <= 0D || intrinsicHeight <= 0D) {
            return new OfficeImageProjection(new OfficeImagePlacement(x, y, width, height));
        }
        ResolveAlignmentFactors(alignment, out double alignX, out double alignY);
        double scale = slice
            ? Math.Max(width / intrinsicWidth, height / intrinsicHeight)
            : Math.Min(width / intrinsicWidth, height / intrinsicHeight);
        double renderedWidth = intrinsicWidth * scale;
        double renderedHeight = intrinsicHeight * scale;
        if (!slice) {
            return new OfficeImageProjection(new OfficeImagePlacement(
                x + (width - renderedWidth) * alignX,
                y + (height - renderedHeight) * alignY,
                renderedWidth,
                renderedHeight));
        }
        double visibleWidth = Math.Min(1D, width / renderedWidth);
        double visibleHeight = Math.Min(1D, height / renderedHeight);
        double horizontalCrop = 1D - visibleWidth;
        double verticalCrop = 1D - visibleHeight;
        OfficeImageSourceCrop crop = OfficeImageSourceCrop.FromStrictFractions(
            horizontalCrop * alignX,
            verticalCrop * alignY,
            horizontalCrop * (1D - alignX),
            verticalCrop * (1D - alignY));
        return new OfficeImageProjection(new OfficeImagePlacement(x, y, width, height), crop);
    }
}
