namespace OfficeIMO.Drawing;

/// <summary>
/// Format-specific settings used by the shared raster encoder.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeRasterEncodingOptions {
    internal double ResolvedDpiX { get; private set; } = 96D;
    internal double ResolvedDpiY { get; private set; } = 96D;

    /// <summary>RGB profile of the picture being saved, written although <see cref="Metadata"/> is not set.</summary>
    internal byte[]? ColorProfile { get; set; }

    private long? _maxEncodedBytes;

    /// <summary>
    /// Maximum bytes <see cref="OfficeRasterImageEncoder"/> may produce; at least one byte, and 128 MiB by default.
    /// Unless this is set, a single TIFF picture without <see cref="Metadata"/> may use one and a half times the size of its pixels when that is more.
    /// The ceiling is enforced as bytes are written. Writing <see cref="Metadata"/> never exceeds 128 MiB.
    /// Image exports use <see cref="OfficeOutputOptions.MaxOutputBytes"/> instead.
    /// </summary>
    public long MaxEncodedBytes {
        get => _maxEncodedBytes ?? OfficeRasterGuards.MaxEncodedBytes;
        set {
            if (value < 1L) throw new ArgumentOutOfRangeException(nameof(MaxEncodedBytes), "The encoding ceiling must be at least one byte.");
            _maxEncodedBytes = value;
        }
    }

    /// <summary>The ceiling for one picture: the one that was set, or a default that leaves room for the largest TIFF its pixels can need.</summary>
    internal long GetMaxEncodedBytes(OfficeRasterImage image, OfficeImageExportFormat format) =>
        _maxEncodedBytes ?? (format == OfficeImageExportFormat.Tiff
            ? Math.Max(OfficeRasterGuards.MaxEncodedBytes, image.PixelBuffer.LongLength / 2L * 3L)
            : OfficeRasterGuards.MaxEncodedBytes);

    /// <summary>
    /// Primary-image metadata written by <see cref="OfficeRasterImageEncoder"/>, or null to write only density and the color profile of the picture.
    /// </summary>
    /// <remarks>
    /// JPEG, PNG, WebP, TIFF, BMP, and GIF carry the supported profile families; AVIF carries Exif, XMP and ICC; portable maps, TGA, and icons omit them.
    /// A nullable <see cref="Resolution"/> takes precedence over the metadata density; otherwise the metadata supplies it, including
    /// a unitless aspect ratio. TIFF page sets apply the metadata to the primary page only; animations carry it once for the file. No ICC color transform is applied to
    /// pixels when this is set, and only the profile given here is written. Image exports write their own metadata and reject a value here.
    /// </remarks>
    public OfficeImageMetadata? Metadata { get; set; }

    /// <summary>
    /// Whether encoding throws when the output container has no carrier for a supplied <see cref="Metadata"/> profile family.
    /// The default is false, which omits those families.
    /// </summary>
    /// <remarks>This checks profile families only; JPEG or lossy WebP pixel compression may still be lossy.</remarks>
    public bool RequireMetadataPreservation { get; set; }

    /// <summary>Writes format-appropriate resolution metadata when supported.</summary>
    public bool WriteResolutionMetadata { get; set; } = true;

    /// <summary>
    /// Explicit native resolution override shared by raster encoders. Null retains the selected format's own settings.
    /// </summary>
    /// <remarks>TIFF retains native units, including aspect ratio. Other encoders require physical resolution
    /// unless <see cref="Metadata"/> is set, which preserves a unitless ratio in PNG, JPEG, or GIF container metadata.</remarks>
    public OfficeImageResolution? Resolution { get; set; }

    /// <summary>PNG encoding settings.</summary>
    public OfficePngEncodeOptions Png { get; set; } = new OfficePngEncodeOptions();

    /// <summary>JPEG encoding settings.</summary>
    public OfficeJpegEncodeOptions Jpeg { get; set; } = new OfficeJpegEncodeOptions();

    /// <summary>TIFF encoding settings.</summary>
    public OfficeTiffEncodeOptions Tiff { get; set; } = new OfficeTiffEncodeOptions();

    /// <summary>WebP compression mode, quality, and density settings.</summary>
    public OfficeWebpEncodeOptions Webp { get; set; } = new OfficeWebpEncodeOptions { WritePhysicalResolution = true };

    /// <summary>GIF palette settings.</summary>
    public OfficeGifEncodeOptions Gif { get; set; } = new OfficeGifEncodeOptions();

    /// <summary>AVIF quality and encoding effort.</summary>
    public OfficeAvifEncodeOptions Avif { get; set; } = new OfficeAvifEncodeOptions();

    /// <summary>Creates an independent copy of these settings. Encoding checks them.</summary>
    public OfficeRasterEncodingOptions Clone() {
        var clone = new OfficeRasterEncodingOptions {
            Png = Png is not { } png ? null! : new OfficePngEncodeOptions {
                Compression = png.Compression,
                Effort = png.Effort,
                RequireRgbColorSpace = png.RequireRgbColorSpace,
                RequireGrayColorSpace = png.RequireGrayColorSpace,
                DpiX = png.DpiX,
                DpiY = png.DpiY,
                WritePhysicalResolution = png.WritePhysicalResolution
            },
            Jpeg = Jpeg is not { } jpeg ? null! : new OfficeJpegEncodeOptions {
                Quality = jpeg.Quality,
                Subsampling = jpeg.Subsampling,
                Progressive = jpeg.Progressive,
                OptimizeHuffman = jpeg.OptimizeHuffman,
                Metadata = jpeg.Metadata,
                WriteJfifHeader = jpeg.WriteJfifHeader,
                Background = jpeg.Background,
                KeepColorComponents = jpeg.KeepColorComponents,
                DpiX = jpeg.DpiX,
                DpiY = jpeg.DpiY,
                RetainedManagedBytes = jpeg.RetainedManagedBytes
            },
            Tiff = Tiff is not { } tiff ? null! : new OfficeTiffEncodeOptions {
                RequestedCompression = tiff.RequestedCompression,
                Predictor = tiff.Predictor,
                DpiX = tiff.DpiX,
                DpiY = tiff.DpiY,
                Resolution = tiff.Resolution,
                WriteResolution = tiff.WriteResolution
            },
            Webp = Webp is not { } webp ? null! : new OfficeWebpEncodeOptions {
                Mode = webp.Mode,
                Effort = webp.Effort,
                Quality = webp.Quality,
                DpiX = webp.DpiX,
                DpiY = webp.DpiY,
                WritePhysicalResolution = webp.WritePhysicalResolution,
                RetainedManagedBytes = webp.RetainedManagedBytes
            },
            Gif = Gif is not { } gif ? null! : new OfficeGifEncodeOptions {
                MaxColors = gif.MaxColors,
                Dither = gif.Dither,
                DpiX = gif.DpiX,
                DpiY = gif.DpiY
            },
            Avif = Avif is not { } avif ? null! : new OfficeAvifEncodeOptions {
                Lossless = avif.Lossless, Quality = avif.Quality,
                Effort = avif.Effort,
                DpiX = avif.DpiX,
                DpiY = avif.DpiY
            }
        };
        clone.WriteResolutionMetadata = WriteResolutionMetadata;
        clone.Resolution = Resolution;
        clone._maxEncodedBytes = _maxEncodedBytes;
        clone.Metadata = Metadata?.Clone();
        clone.RequireMetadataPreservation = RequireMetadataPreservation;
        clone.ColorProfile = ColorProfile;
        clone.ResolvedDpiX = ResolvedDpiX;
        clone.ResolvedDpiY = ResolvedDpiY;
        return clone;
    }

    /// <summary>The checked copy one encoding works on.</summary>
    internal OfficeRasterEncodingOptions Snapshot() {
        if (Png == null) throw new InvalidOperationException("PNG encoding options cannot be null.");
        if (Jpeg == null) throw new InvalidOperationException("JPEG encoding options cannot be null.");
        if (Tiff == null) throw new InvalidOperationException("TIFF encoding options cannot be null.");
        if (Webp == null) throw new InvalidOperationException("WebP encoding options cannot be null.");
        if (Gif == null) throw new InvalidOperationException("GIF encoding options cannot be null.");
        if (Avif == null) throw new InvalidOperationException("AVIF encoding options cannot be null.");
        return Clone();
    }

    internal OfficeRasterEncodingOptions Resolve(
        OfficeImageExportFormat format,
        double scaleRatio = 1D) {
        if (!format.IsRaster()) {
            throw new ArgumentException("A raster output format is required.", nameof(format));
        }
        if (scaleRatio <= 0D || double.IsNaN(scaleRatio) || double.IsInfinity(scaleRatio)) {
            throw new ArgumentOutOfRangeException(nameof(scaleRatio));
        }

        OfficeRasterEncodingOptions resolved = Snapshot();
        OfficeImageResolution? resolution = Resolution;
        if (resolution != null && resolution.Unit == OfficeImageResolutionUnit.AspectRatio &&
            format != OfficeImageExportFormat.Tiff && resolved.WriteResolutionMetadata) {
            throw new ArgumentException("A unitless resolution override requires TIFF or Metadata.", nameof(Resolution));
        }
        double dpiX;
        double dpiY;
        switch (format) {
            case OfficeImageExportFormat.Png:
                dpiX = resolution?.PhysicalDpiX ?? resolved.Png.DpiX;
                dpiY = resolution?.PhysicalDpiY ?? resolved.Png.DpiY;
                resolved.Png.DpiX = dpiX * scaleRatio;
                resolved.Png.DpiY = dpiY * scaleRatio;
                resolved.Png.WritePhysicalResolution &= resolved.WriteResolutionMetadata;
                break;
            case OfficeImageExportFormat.Jpeg:
                dpiX = resolution?.PhysicalDpiX ?? resolved.Jpeg.DpiX;
                dpiY = resolution?.PhysicalDpiY ?? resolved.Jpeg.DpiY;
                resolved.Jpeg.DpiX = dpiX * scaleRatio;
                resolved.Jpeg.DpiY = dpiY * scaleRatio;
                resolved.Jpeg.WriteJfifHeader &= resolved.WriteResolutionMetadata;
                break;
            case OfficeImageExportFormat.Tiff:
                dpiX = resolution?.PhysicalDpiX ?? resolved.Tiff.Resolution?.PhysicalDpiX ?? resolved.Tiff.DpiX;
                dpiY = resolution?.PhysicalDpiY ?? resolved.Tiff.Resolution?.PhysicalDpiY ?? resolved.Tiff.DpiY;
                // Native-derived values belong to Resolution, whose rational storage
                // bounds differ from authored legacy DPI. Keep them out of DpiX/Y;
                // explicit shared overrides use native rational storage as well.
                if (resolved.Tiff.Resolution == null && resolution == null) {
                    resolved.Tiff.DpiX = dpiX * scaleRatio;
                }
                if (resolved.Tiff.Resolution == null && resolution == null) {
                    resolved.Tiff.DpiY = dpiY * scaleRatio;
                }
                if (resolution != null || resolved.Tiff.Resolution != null) {
                    OfficeImageResolution native = resolution ?? resolved.Tiff.Resolution!;
                    resolved.Tiff.Resolution = new OfficeImageResolution(native.Horizontal * scaleRatio, native.Vertical * scaleRatio, native.Unit);
                }
                resolved.Tiff.WriteResolution &= resolved.WriteResolutionMetadata;
                break;
            case OfficeImageExportFormat.Webp:
                dpiX = resolution?.PhysicalDpiX ?? resolved.Webp.DpiX;
                dpiY = resolution?.PhysicalDpiY ?? resolved.Webp.DpiY;
                resolved.Webp.DpiX = dpiX * scaleRatio;
                resolved.Webp.DpiY = dpiY * scaleRatio;
                resolved.Webp.WritePhysicalResolution &= resolved.WriteResolutionMetadata;
                break;
            case OfficeImageExportFormat.Bmp:
            case OfficeImageExportFormat.Pbm:
            case OfficeImageExportFormat.Tga:
            case OfficeImageExportFormat.Icon:
            case OfficeImageExportFormat.Gif:
            case OfficeImageExportFormat.Avif:
                dpiX = resolution?.PhysicalDpiX ?? 96D;
                dpiY = resolution?.PhysicalDpiY ?? 96D;
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(format));
        }

        resolved.ResolvedDpiX = dpiX * scaleRatio;
        resolved.ResolvedDpiY = dpiY * scaleRatio;
        if (resolution != null) resolved.Resolution = new OfficeImageResolution(resolution.Horizontal * scaleRatio, resolution.Vertical * scaleRatio, resolution.Unit);
        if (resolved.ColorProfile is { } profile) {
            resolved.Png.ColorProfile = resolved.Tiff.ColorProfile = resolved.Webp.ColorProfile = resolved.Avif.ColorProfile = profile;
            // Gray pixels need all three components, or the profile would not fit the file.
            resolved.Png.RequireRgbColorSpace = resolved.Jpeg.KeepColorComponents = true;
            resolved.Jpeg.Metadata = OfficeJpegMetadata.FromOwned(null, null, profile);
        }
        // Preserve native units through nested export/streaming resolution.
        return resolved;
    }
}
