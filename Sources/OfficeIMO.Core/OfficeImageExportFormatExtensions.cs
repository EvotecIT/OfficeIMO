using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Shared metadata for dependency-free image export formats.
/// </summary>
public static class OfficeImageExportFormatExtensions {
    /// <summary>Returns the encoded container format corresponding to this export route.</summary>
    /// <remarks>PBM output belongs to the broader PortableMap container family. PNG output can also carry APNG frames.</remarks>
    public static OfficeImageFormat GetContainerFormat(this OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => OfficeImageFormat.Png,
        OfficeImageExportFormat.Svg => OfficeImageFormat.Svg,
        OfficeImageExportFormat.Jpeg => OfficeImageFormat.Jpeg,
        OfficeImageExportFormat.Tiff => OfficeImageFormat.Tiff,
        OfficeImageExportFormat.Webp => OfficeImageFormat.Webp,
        OfficeImageExportFormat.Bmp => OfficeImageFormat.Bmp,
        OfficeImageExportFormat.Pbm => OfficeImageFormat.PortableMap,
        OfficeImageExportFormat.Tga => OfficeImageFormat.Tga,
        OfficeImageExportFormat.Icon => OfficeImageFormat.Icon,
        OfficeImageExportFormat.Gif => OfficeImageFormat.Gif,
        OfficeImageExportFormat.Avif => OfficeImageFormat.Avif,
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };
    /// <summary>Returns the conventional file extension, including the leading dot.</summary>
    public static string GetFileExtension(this OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => ".png",
        OfficeImageExportFormat.Svg => ".svg",
        OfficeImageExportFormat.Jpeg => ".jpg",
        OfficeImageExportFormat.Tiff => ".tiff",
        OfficeImageExportFormat.Webp => ".webp",
        OfficeImageExportFormat.Bmp => ".bmp",
        OfficeImageExportFormat.Pbm => ".pbm",
        OfficeImageExportFormat.Tga => ".tga",
        OfficeImageExportFormat.Icon => ".ico",
        OfficeImageExportFormat.Gif => ".gif",
        OfficeImageExportFormat.Avif => ".avif",
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    /// <summary>Returns the Internet media type for the encoded image.</summary>
    public static string GetContentType(this OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => "image/png",
        OfficeImageExportFormat.Svg => "image/svg+xml",
        OfficeImageExportFormat.Jpeg => "image/jpeg",
        OfficeImageExportFormat.Tiff => "image/tiff",
        OfficeImageExportFormat.Webp => "image/webp",
        OfficeImageExportFormat.Bmp => "image/bmp",
        OfficeImageExportFormat.Pbm => "image/x-portable-bitmap",
        OfficeImageExportFormat.Tga => "image/x-tga",
        OfficeImageExportFormat.Icon => "image/vnd.microsoft.icon",
        OfficeImageExportFormat.Gif => "image/gif",
        OfficeImageExportFormat.Avif => "image/avif",
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    /// <summary>Returns whether a path extension is conventional for this output format.</summary>
    public static bool HasFileExtension(this OfficeImageExportFormat format, string? extension) {
        if (string.IsNullOrWhiteSpace(extension)) return false;
        string normalized = extension![0] == '.' ? extension : "." + extension;
        return format switch {
            OfficeImageExportFormat.Png => normalized.Equals(".png", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Svg => normalized.Equals(".svg", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Jpeg => normalized.Equals(".jpg", StringComparison.OrdinalIgnoreCase) ||
                                            normalized.Equals(".jpeg", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Tiff => normalized.Equals(".tif", StringComparison.OrdinalIgnoreCase) ||
                                            normalized.Equals(".tiff", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Webp => normalized.Equals(".webp", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Bmp => normalized.Equals(".bmp", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Pbm => normalized.Equals(".pbm", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Tga => normalized.Equals(".tga", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Icon => normalized.Equals(".ico", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Gif => normalized.Equals(".gif", StringComparison.OrdinalIgnoreCase),
            OfficeImageExportFormat.Avif => normalized.Equals(".avif", StringComparison.OrdinalIgnoreCase),
            _ => throw new ArgumentOutOfRangeException(nameof(format))
        };
    }

    /// <summary>Returns whether the format is backed by raster pixels.</summary>
    public static bool IsRaster(this OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Png => true,
        OfficeImageExportFormat.Jpeg => true,
        OfficeImageExportFormat.Tiff => true,
        OfficeImageExportFormat.Webp => true,
        OfficeImageExportFormat.Bmp or OfficeImageExportFormat.Pbm or OfficeImageExportFormat.Tga or OfficeImageExportFormat.Icon or OfficeImageExportFormat.Gif or OfficeImageExportFormat.Avif => true,
        OfficeImageExportFormat.Svg => false,
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };
}
