using System.Threading;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    /// <summary>The pixels per drawing unit of a metafile decoded without a target size: twice the 96 dpi of the drawing units.</summary>
    private const double NaturalRasterScale = 2D;
    private const double MaximumRasterDimension = 4096D;

    private const string OmittedAttribute = "data-omitted=\"";

    /// <summary>
    /// Converts a metafile to SVG when that is the best picture of it: it is complete, or no codec of the caller could draw the rest.
    /// </summary>
    internal static bool TryConvertPreferred(byte[]? data, IOfficeRasterImageCodec? codec, out byte[] svg, out string? omitted, CancellationToken cancellationToken) =>
        TryConvert(data, 0, out svg, out omitted, cancellationToken) && (omitted == null || OfficeRasterImageCodecs.Resolve(codec) == null);

    /// <summary>The records a converted SVG names as missing, or <c>null</c> for a complete picture or any other SVG.</summary>
    internal static string? ReadOmitted(byte[] svg) {
        string head = System.Text.Encoding.UTF8.GetString(svg, 0, Math.Max(0, Array.IndexOf(svg, (byte)'>')));
        int start = head.IndexOf(OmittedAttribute, StringComparison.Ordinal);
        if (start < 0) return null;
        start += OmittedAttribute.Length;
        int close = head.IndexOf('"', start);
        return close > start ? head.Substring(start, close - start) : null;
    }

    /// <summary>Names the records that <paramref name="source"/> misses in an SVG made from it as well.</summary>
    internal static byte[] CopyOmitted(byte[] source, byte[] svg) {
        if (ReadOmitted(source) is not { } omitted) return svg;
        string text = System.Text.Encoding.UTF8.GetString(svg);
        int at = text.IndexOf("<svg", StringComparison.Ordinal) + 4;
        return System.Text.Encoding.UTF8.GetBytes(text.Insert(at, " " + OmittedAttribute + omitted + "\""));
    }

    /// <summary>Reads EMF or WMF bytes as a vector drawing.</summary>
    /// <param name="data">The metafile bytes.</param>
    /// <param name="drawing">The drawing, or <c>null</c> when the bytes are not a metafile that draws something.</param>
    /// <param name="omitted">The records that are not drawn, or <c>null</c> when the picture is complete.</param>
    /// <param name="cancellationToken">Cancels a long conversion.</param>
    internal static bool TryReadDrawing(byte[]? data, out OfficeDrawing? drawing, out string? omitted, CancellationToken cancellationToken) {
        drawing = null;
        if (!TryConvert(data, 0, out byte[] svg, out omitted, cancellationToken)) return false;
        if (!OfficeSvgDrawingReader.TryRead(svg, CreateReaderOptions(cancellationToken), out drawing, out int unsupported) || drawing == null) return false;
        if (unsupported > 0) omitted = (omitted == null ? string.Empty : omitted + ", ") + "elements outside the drawing limits";
        return true;
    }

    /// <summary>The SVG reader limits for a converted metafile, whose record count and output size the converter already bounds.</summary>
    internal static OfficeSvgDrawingReaderOptions CreateReaderOptions(CancellationToken cancellationToken) => new() {
        MaxElements = OfficeSvgDrawingReaderOptions.MaxAllowedElements,
        MaxGeometryCommands = 500_000,
        CancellationToken = cancellationToken
    };

    /// <summary>Draws EMF or WMF bytes as pixels in their natural size, bounded by the pixel limit.</summary>
    internal static bool TryRender(byte[] data, long maximumPixels, out OfficeRasterImage? image, out string? omitted, CancellationToken cancellationToken) {
        image = null;
        if (!TryReadDrawing(data, out OfficeDrawing? drawing, out omitted, cancellationToken)) return false;
        double width = drawing!.Width, height = drawing.Height;
        // The rendered size is rounded up, so the limit leaves room for one more row and column.
        double scale = Math.Min(NaturalRasterScale, Math.Min(MaximumRasterDimension / Math.Max(width, height), Math.Sqrt(maximumPixels / (width * height))));
        while (Math.Ceiling(width * scale) * Math.Ceiling(height * scale) > maximumPixels && scale > 1e-3D) scale *= 0.9D;
        try {
            image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                Scale = scale, Background = OfficeColor.Transparent, MaxRasterPixels = Math.Max(maximumPixels, 1L), MaxClipEdgeChecks = MaximumClipEdgeChecks,
                CancellationToken = cancellationToken
            });
            return true;
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException or OfficeRasterWorkLimitException) {
            return false;
        }
    }

    /// <summary>Clip work allowed for one metafile: clip-art clips nearly every element with a curved path.</summary>
    internal const long MaximumClipEdgeChecks = 1_000_000_000L;

    /// <summary>The message for a metafile that is drawn in part.</summary>
    internal static string DescribeOmission(string omitted) =>
        "The Windows metafile was drawn without some of its content: " + omitted + ".";

    /// <summary>The warning for a metafile that is drawn in part.</summary>
    internal static OfficeDiagnostic CreateOmissionDiagnostic(string omitted, string? source) =>
        OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning, OfficeImageExportDiagnosticCodes.SourceSvgPreviewLoss,
            DescribeOmission(omitted), source, OfficeConversionLossKind.Omission);

    /// <summary>Asks the codec of the caller for a metafile the converter draws in part or not at all.</summary>
    internal static bool TryDecodeWithCallerCodec(byte[] data, IOfficeRasterImageCodec? codec, long maximumPixels,
        CancellationToken cancellationToken, out OfficeRasterImage? image) {
        image = null;
        codec = OfficeRasterImageCodecs.Resolve(codec);
        if (codec == null) return false;
        bool decoded;
        try {
            decoded = codec.TryDecode((byte[])data.Clone(), OfficeImageInfo.GetContentType(IsEmf(data) ? OfficeImageFormat.Emf : OfficeImageFormat.Wmf), out image);
        } catch (Exception exception) when (exception is ArgumentException or FormatException or NotSupportedException or IOException
            or InvalidOperationException or OverflowException) {
            decoded = false;
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (decoded && image != null && OfficeRasterImageDecoder.IsWithinPixelLimit(image.Width, image.Height, maximumPixels)) return true;
        image = null;
        return false;
    }
}
