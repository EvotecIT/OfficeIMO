using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void ApplyPlacementAwareImageOptimization(
        PageImage image,
        PdfCreateOptions documentOptions,
        Dictionary<string, OfficeImageOptimizationResult> cache,
        System.Threading.CancellationToken cancellationToken) {
        PdfImageOptimizationOptions? options = documentOptions.ImageOptimizationSnapshot;
        if (options?.Enabled != true) return;
        if (!CanOptimizeImageFormat(image.Info.Format)) {
            ReportImageOptimization(documentOptions, image, "image-optimization-unsupported", "Original image format was preserved.");
            return;
        }

        // W/H are the full source placement after the render plan has expanded for crop and fit.
        int targetWidth = ResolvePlacementPixelSize(image.W * (image.PlacementScale ?? 1D), options.TargetDpi);
        int targetHeight = ResolvePlacementPixelSize(image.H * (image.PlacementScale ?? 1D), options.TargetDpi);
        bool downsample = options.Mode != OfficeImageOptimizationMode.Recompress &&
            RequiresDownsampling(image.Info, targetWidth, targetHeight, options.DownsampleThreshold);
        bool recompress = options.Mode != OfficeImageOptimizationMode.Downsample && image.Info.Format == OfficeImageFormat.Jpeg;
        bool metadataPolicy = options.MetadataPolicy == OfficeImageMetadataPolicy.Strip ||
            (options.MetadataPolicy == OfficeImageMetadataPolicy.SelectiveCopy && options.MetadataSelection != OfficeImageMetadataKinds.All);
        if (!downsample && !recompress && !metadataPolicy) return;
        if (!downsample) {
            targetWidth = image.Info.Width;
            targetHeight = image.Info.Height;
        } else {
            double scale = Math.Min(1D, Math.Max(targetWidth / (double)image.Info.Width, targetHeight / (double)image.Info.Height));
            targetWidth = Math.Max(1, (int)Math.Ceiling(image.Info.Width * scale));
            targetHeight = Math.Max(1, (int)Math.Ceiling(image.Info.Height * scale));
        }

        string cacheKey = BuildPlacementOptimizationCacheKey(image.Data, targetWidth, targetHeight, options);
        if (!cache.TryGetValue(cacheKey, out OfficeImageOptimizationResult? result)) {
            try {
                result = OfficeImageOptimizer.Optimize(
                    image.Data,
                    new OfficeImageOptimizationRequest(targetWidth, targetHeight) {
                        Mode = options.Mode,
                        ResamplingMode = options.ResamplingMode,
                        JpegQuality = options.JpegQuality,
                        MetadataPolicy = options.MetadataPolicy,
                        MetadataSelection = options.MetadataSelection,
                        KeepOriginalWhenNotSmaller = options.KeepOriginalWhenNotSmaller
                    }, cancellationToken: cancellationToken);
            } catch (Exception exception) when (
                exception is ArgumentException ||
                exception is FormatException ||
                exception is InvalidOperationException || exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch } ||
                exception is OverflowException) {
                ReportImageOptimization(documentOptions, image, "image-optimization-failed", "Original image retained because optimization failed: " + exception.Message);
                return;
            }

            cache[cacheKey] = result;
        }

        if (!result.Changed) {
            ReportImageOptimization(documentOptions, image, "image-optimization-preserved", "Original image retained: " + result.Status + ".");
            return;
        }
        bool removesMetadata = result.Metadata.HasLoss || result.Metadata.Stripped != OfficeImageMetadataKinds.None;
        if (removesMetadata && !options.AllowMetadataLoss) {
            ReportImageOptimization(documentOptions, image, "image-optimization-metadata-loss", "Original image retained because the candidate would lose metadata.");
            return;
        }
        ReportImageOptimization(documentOptions, image, "image-optimized",
            "Encoded image changed from " + result.OriginalEncodedLength.ToString(CultureInfo.InvariantCulture) + " to " +
            result.FinalEncodedLength.ToString(CultureInfo.InvariantCulture) + " bytes; " +
            result.Final.Width.ToString(CultureInfo.InvariantCulture) + "x" + result.Final.Height.ToString(CultureInfo.InvariantCulture) + " pixels.");
        if (removesMetadata) {
            ReportImageOptimization(documentOptions, image, "image-optimization-metadata-removed",
                "Image metadata removed: lost " + result.Metadata.Lost + "; stripped " + result.Metadata.Stripped + ".",
                OfficeDiagnosticSeverity.Warning);
        }
        PdfDocument.PreparedImage prepared = PdfDocument.PrepareImageBytes(result.Bytes, cancellationToken);
        image.Data = prepared.Data;
        image.Info = prepared.Info;
        image.PreparedStream = prepared.PreparedStream;
    }

    private static void ReportImageOptimization(PdfCreateOptions options, PageImage image, string code, string message,
        OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Information) =>
        options.AddLayoutDiagnostic(code, "image at " + image.X.ToString("R", CultureInfo.InvariantCulture) + "," +
            image.Y.ToString("R", CultureInfo.InvariantCulture), message, PdfLayoutDiagnosticKind.ImageOptimization,
            severity, image.X, image.Y, image.W, image.H);

    // Recompress the prepared stream only. Untouched PNGs retain their original IDAT
    // payload, and the same source can be written again with different settings.
    private static void TryCompressBilevelScan(PageImage source, PdfImageStream stream,
        Dictionary<string, (byte[] Data, string Suffix)?> cache, CancellationToken token) {
        if (source.Info.Format != OfficeImageFormat.Png || stream.BitsPerComponent != 1 ||
            stream.SoftMask != null || stream.IccProfile != null || stream.IndexedPalette != null ||
            stream.DictionarySuffix != BuildPngPredictorDictionarySuffix("/DeviceGray", 1, stream.PixelWidth, 1)) return;

        // The encoded samples are independent of placement and interpolation.
        // Cache unsuccessful attempts too, without retaining decoded pixels.
        string key = BuildImageXObjectCacheKey(stream);
        if (!cache.TryGetValue(key, out var compression)) {
            compression = CompressBilevelScan(source, stream, token);
            cache.Add(key, compression);
        }
        if (compression is { } result) {
            stream.Data = result.Data;
            stream.DictionarySuffix = result.Suffix;
        }
    }

    private static (byte[] Data, string Suffix)? CompressBilevelScan(PageImage source, PdfImageStream stream, CancellationToken token) {
        // Group 4 uses an RGBA buffer and two transition rows. Bound this optional
        // conversion independently of the much smaller packed PNG representation.
        if ((long)stream.PixelWidth * stream.PixelHeight > 16 * 1024 * 1024 || stream.PixelWidth > 32768 ||
            !OfficePngReader.TryDecode(source.Data, token, out var raster) || raster == null ||
            raster.Width != stream.PixelWidth || raster.Height != stream.PixelHeight) return null;

        byte[] encoded = OfficeFaxEncoder.EncodeGroup4(raster, token);
        string suffix = " /ColorSpace /DeviceGray /BitsPerComponent 1 /Filter /CCITTFaxDecode /DecodeParms << /K -1 /Columns " +
            stream.PixelWidth.ToString(CultureInfo.InvariantCulture) + " /Rows " +
            stream.PixelHeight.ToString(CultureInfo.InvariantCulture) + " >>";
        if (encoded.Length + suffix.Length >= stream.Data.Length + stream.DictionarySuffix.Length) return null;
        return (encoded, suffix);
    }

    private static bool CanOptimizeImageFormat(OfficeImageFormat format) =>
        format == OfficeImageFormat.Png || format == OfficeImageFormat.Jpeg || format == OfficeImageFormat.Bmp ||
        format == OfficeImageFormat.Gif || format == OfficeImageFormat.Tiff || format == OfficeImageFormat.Webp;

    private static bool RequiresDownsampling(OfficeImageInfo info, int targetWidth, int targetHeight, double threshold) =>
        info.Width > targetWidth * threshold || info.Height > targetHeight * threshold;

    private static int ResolvePlacementPixelSize(double points, double dpi) {
        double pixels = Math.Ceiling(Math.Abs(points) * dpi / 72D);
        return pixels >= int.MaxValue ? int.MaxValue : Math.Max(1, (int)pixels);
    }

    private static string BuildPlacementOptimizationCacheKey(
        byte[] data,
        int targetWidth,
        int targetHeight,
        PdfImageOptimizationOptions options) {
        using var hash = SHA256.Create();
        AppendHashBytes(hash, data);
        hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        string sourceHash = OfficeRuntimeCompatibility.ToLowerHexString(hash.Hash ?? Array.Empty<byte>());
        return sourceHash + ":" +
            ((int)options.Mode).ToString(CultureInfo.InvariantCulture) + ":" +
            ((int)options.MetadataPolicy).ToString(CultureInfo.InvariantCulture) + ":" +
            ((int)options.MetadataSelection).ToString(CultureInfo.InvariantCulture) + ":" +
            targetWidth.ToString(CultureInfo.InvariantCulture) + "x" +
            targetHeight.ToString(CultureInfo.InvariantCulture) + ":" +
            ((int)options.ResamplingMode).ToString(CultureInfo.InvariantCulture) + ":" +
            options.JpegQuality.ToString(CultureInfo.InvariantCulture) + ":" +
            (options.KeepOriginalWhenNotSmaller ? "1" : "0");
    }
}
