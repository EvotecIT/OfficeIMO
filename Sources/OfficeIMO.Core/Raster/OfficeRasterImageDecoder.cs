namespace OfficeIMO.Drawing;

/// <summary>
/// Shared dependency-free decoder for raster image bytes that can be painted by <see cref="OfficeRasterCanvas"/>.
/// </summary>
/// <remarks>
/// AVIF and HEIC pictures are converted from their CICP values, and like PNG, JPEG, WebP, TIFF, BMP, GIF, JPEG 2000 and JPEG XR pictures
/// from an embedded ICC profile, to sRGB. Profiles are not applied when <see cref="OfficeRasterDecodeOptions.KeepSourceColors"/> is set, which the public
/// load methods do to keep the profile with its colors. A profile that cannot be applied leaves the stored values and is reported. The gamma and chromaticities of a PNG without one count as its profile.
/// </remarks>
internal static partial class OfficeRasterImageDecoder {
    /// <summary>
    /// Human-readable summary of raster formats currently decoded by the managed renderer.
    /// </summary>
    public const string SupportedFormatDescription = "PNG and APNG frames, JPEG, bounded classic TIFF pages, unsigned eight/sixteen-bit and finite fixed/floating-point gray/RGB JPEG XR, BMP with palette, 16, 24 or 32 bits and run-length compression, composed GIF frames, still and animated VP8L and VP8 WebP with optional alpha, bounded 8, 10 and 12-bit AVIF still pictures, also as grids, with optional straight alpha, bounded PNG/DIB icon entries, portable bitmap/graymap/pixmap, the managed TGA subset, and Windows metafiles (EMF, EMF+ and WMF) drawn at 192 dpi";

    /// <summary>
    /// Attempts to decode image bytes into an RGBA raster buffer supported by dependency-free export.
    /// </summary>
    /// <remarks>
    /// Returns <see langword="false"/> for unsupported, malformed, or over-limit input; cancellation and invalid options still throw.
    /// On success <see cref="OfficeRasterImage.DecodeInfo"/> holds the source format, frame, loss, and orientation evidence.
    /// Use <see cref="Decode(byte[], OfficeRasterDecodeOptions, CancellationToken)"/> to get the failure reason as an exception.
    /// </remarks>
    /// <param name="bytes">Encoded raster container.</param>
    /// <param name="image">The decoded image on success, otherwise null.</param>
    /// <param name="options">Frame selection, loss, resource, and codec policy.</param>
    /// <param name="cancellationToken">Cancels parsing and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static bool TryDecode(byte[]? bytes, out OfficeRasterImage? image, OfficeRasterDecodeOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        if (!TryDecode(bytes, options.WithCancellation(cancellationToken), out image, out OfficeRasterDecodeInfo info) || image == null) {
            image = null;
            return false;
        }
        image.DecodeInfo = info;
        return true;
    }

    /// <summary>
    /// Attempts to decode image bytes into tightly packed, top-to-bottom, straight-alpha RGBA bytes that the caller owns.
    /// </summary>
    /// <remarks>
    /// Unlike <see cref="OfficeRasterImage.GetPixels"/> after a decode, the managed decoders hand over the buffer they decoded into,
    /// so the pixels are not copied.
    /// </remarks>
    internal static bool TryDecodeRgba32(byte[]? bytes, out byte[]? pixels, out int width, out int height) =>
        TryDecodeRgba32(bytes, options: null, out pixels, out width, out height, out _);

    /// <summary>
    /// Attempts to decode image bytes into caller-owned RGBA bytes using explicit frame, loss, resource, and cancellation policy.
    /// </summary>
    /// <remarks>
    /// Pixels decoded by the managed decoders are returned without a copy. Pixels from a caller-supplied codec are
    /// copied, because that codec may keep the image it returned; the method returns <see langword="false"/> when that
    /// copy would exceed the managed working-set limit.
    /// </remarks>
    internal static bool TryDecodeRgba32(
        byte[]? bytes,
        OfficeRasterDecodeOptions? options,
        out byte[]? pixels,
        out int width,
        out int height,
        out OfficeRasterDecodeInfo info) {
        pixels = null;
        width = 0;
        height = 0;
        if (!TryDecode(bytes, options, out OfficeRasterImage? image, out info) || image == null) return false;
        // Admission covers the decode, not the copy, so an image too large to copy is reported, not thrown.
        if (info.UsedCallerCodec && !image.CanCopyPixels) {
            info = new OfficeRasterDecodeInfo(info.Format, info.FrameCount, info.SelectedFrameIndex, succeeded: false,
                "The decoded image is too large to copy within the managed image working-set limit.", info.Container) {
                Failure = OfficeRasterDecodeFailure.DecodedLimit
            };
            return false;
        }
        pixels = info.UsedCallerCodec ? image.GetPixels() : image.PixelBuffer;
        width = image.Width;
        height = image.Height;
        return true;
    }

    /// <summary>
    /// Attempts to decode a bounded raster stream and leaves a seekable stream at its original position.
    /// </summary>
    /// <remarks>Failure and evidence are reported as for <see cref="TryDecode(byte[], out OfficeRasterImage, OfficeRasterDecodeOptions, CancellationToken)"/>.</remarks>
    /// <param name="stream">Stream positioned at the encoded raster container.</param>
    /// <param name="image">The decoded image on success, otherwise null.</param>
    /// <param name="options">Frame selection, loss, resource, and codec policy.</param>
    /// <param name="cancellationToken">Cancels reading, parsing, and decoding.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static bool TryDecode(Stream stream, out OfficeRasterImage? image, OfficeRasterDecodeOptions? options = null,
#pragma warning restore RS0026
        CancellationToken cancellationToken = default) {
        if (!TryDecode(stream, options.WithCancellation(cancellationToken), out image, out OfficeRasterDecodeInfo info) || image == null) {
            image = null;
            return false;
        }
        image.DecodeInfo = info;
        return true;
    }

    internal static bool TryDecode(
        Stream stream,
        OfficeRasterDecodeOptions? options,
        out OfficeRasterImage? image,
        out OfficeRasterDecodeInfo info) {
        ArgumentNullException.ThrowIfNull(stream);
        OfficeRasterDecodeOptions effective = options ?? new OfficeRasterDecodeOptions();
        effective.Validate();
        long originalPosition = stream.CanSeek ? stream.Position : 0L;
        try {
            if (!OfficeBoundedStreamReader.TryRead(
                    stream, effective.MaxEncodedBytes, effective.CancellationToken,
                    out byte[] bytes, out long retainedManagedBytes, out bool exceedsLimit)) {
                image = null;
                info = new OfficeRasterDecodeInfo(OfficeImageFormat.Unknown, 0, effective.FrameIndex, false,
                    "The raster stream is empty or exceeds the configured encoded-size limit.") {
                    Failure = exceedsLimit ? OfficeRasterDecodeFailure.EncodedLimit : OfficeRasterDecodeFailure.InvalidOrUnsupported
                };
                return false;
            }
            return TryDecode(
                bytes,
                effective.WithAdditionalRetainedManagedBytes(retainedManagedBytes),
                out image,
                out info);
        } finally {
            if (stream.CanSeek) stream.Position = originalPosition;
        }
    }

    internal static bool TryDecode(
        byte[]? bytes,
        long maximumRasterPixels,
        System.Threading.CancellationToken cancellationToken,
        out OfficeRasterImage? image) {
        if (maximumRasterPixels <= 0L) throw new System.ArgumentOutOfRangeException(nameof(maximumRasterPixels));
        var options = new OfficeRasterDecodeOptions {
            MaxDecodedPixels = Math.Min(maximumRasterPixels, OfficeRasterGuards.MaxPixels),
            CancellationToken = cancellationToken
        };
        return TryDecode(bytes, options, out image, out _);
    }

    internal static bool IsWithinPixelLimit(int width, int height, long maximumRasterPixels) =>
        width > 0 && height > 0 && width <= maximumRasterPixels && height <= maximumRasterPixels / width;

    // Engines read the decode evidence, including the failure reason, directly.
    internal static bool TryDecode(
        byte[]? bytes,
        OfficeRasterDecodeOptions? options,
        out OfficeRasterImage? image,
        out OfficeRasterDecodeInfo info) {
        var effective = options ?? new OfficeRasterDecodeOptions();
        if (effective.DeepSamples == null) {
            effective = effective.WithAdditionalRetainedManagedBytes(0L);
            effective.DeepSamples = new OfficeDeepSamples();
        }
        OfficeDeepSamples deep = effective.DeepSamples!;
        // Colors that a profile converts are rounded to eight bits once, afterwards, when the full samples fit into memory.
        bool convertsDeepColors = !deep.Keep && !effective.KeepSourceColors && HasDeepColorProfile(bytes, effective);
        if (convertsDeepColors) deep.Keep = true;
        try {
            if (!TryDecodeStoredColors(bytes, effective, out image, out info)) return false;
            if (image == null) return true;
            if (info.Format == OfficeImageFormat.Png) deep.SourceBits = bytes![24];
            else if (info.Format == OfficeImageFormat.Jpeg &&
                OfficeImageReader.TryIdentifyByContent(bytes, null, effective.CancellationToken, out OfficeImageInfo jpeg)) deep.SourceBits = jpeg.JpegSampleBits;
            if (convertsDeepColors && deep.Rgba != null && OfficeIccPixelConverter.GetMaximumProfileBytes(effective.RetainedManagedBytes +
                bytes!.LongLength + image.PixelBuffer.LongLength + deep.Rgba.LongLength * sizeof(ushort)) < OfficeIccPixelConverter.MaximumProfileBytes) deep.Rgba = null;
            if (!info.UsedCallerCodec) info.ColorNote ??= ApplyEmbeddedColorProfile(bytes!, info.Format, effective, ref image);
            image.SourceBits = deep.SourceBits;
            return true;
        } finally {
            if (convertsDeepColors) {
                deep.Keep = false;
                deep.Rgba = null;
            }
        }
    }

    // AVIF and HEIC pictures leave their decoders in sRGB; the other formats still have the colors they were stored with.
    private static bool TryDecodeStoredColors(
        byte[]? bytes,
        OfficeRasterDecodeOptions effective,
        out OfficeRasterImage? image,
        out OfficeRasterDecodeInfo info) {
        image = null;
        effective.Validate();
        effective.CancellationToken.ThrowIfCancellationRequested();
        if (bytes == null || bytes.Length == 0 || bytes.Length > effective.MaxEncodedBytes) {
            info = new OfficeRasterDecodeInfo(OfficeImageFormat.Unknown, 0, effective.FrameIndex, succeeded: false,
                diagnostic: "Raster image bytes are empty or exceed the configured encoded-size limit.") {
                Failure = bytes != null && bytes.Length > effective.MaxEncodedBytes ? OfficeRasterDecodeFailure.EncodedLimit : OfficeRasterDecodeFailure.InvalidOrUnsupported
            };
            return false;
        }
        if (OfficeMetafileSvgConverter.IsMetafile(bytes)) return TryDecodeMetafile(bytes, effective, out image, out info);
        if (!OfficeRasterContainerInspector.TryInspectForDecode(
                bytes, effective, out OfficeRasterContainerInfo? container,
                out OfficeImageFormat detectedFormat, out OfficeRasterImage? inspectedImage,
                out OfficePngContainerValidation pngValidation, out bool exceedsPixelLimit) || container == null) {
            info = new OfficeRasterDecodeInfo(detectedFormat, 0, effective.FrameIndex, succeeded: false,
                diagnostic: (exceedsPixelLimit ? null : OfficeImageReader.DescribeHeifFailure(bytes, effective.CancellationToken)) ??
                    "The raster container is malformed, unsupported, or outside the configured limits.") {
                Failure = exceedsPixelLimit ? OfficeRasterDecodeFailure.DecodedLimit : OfficeRasterDecodeFailure.Unclassified
            };
            return false;
        }
        OfficeImageFormat format = container.Format;
        int frameCount = container.Count;
        if (effective.FrameIndex >= frameCount) {
            info = new OfficeRasterDecodeInfo(format, frameCount, effective.FrameIndex, false,
                "The requested frame or page index is outside the container.", container) { Failure = OfficeRasterDecodeFailure.FrameSelectionOutOfRange };
            return false;
        }
        bool carriesAnimationSemantics = frameCount > 1 || container.IsAnimated;
        if (carriesAnimationSemantics &&
            effective.FrameLossPolicy == OfficeRasterFrameLossPolicy.RejectMultipleFrames) {
            info = new OfficeRasterDecodeInfo(format, frameCount, effective.FrameIndex, false,
                container.IsMultiPage
                    ? "Multi-page TIFF input was rejected by the configured frame-loss policy."
                    : "Animated input was rejected by the configured frame-loss policy.",
                container) { Failure = OfficeRasterDecodeFailure.FramePolicyRejected };
            return false;
        }

        if (format == OfficeImageFormat.Gif) {
            bool decoded = OfficeGifReader.TryDecodeFrame(
                bytes, effective.FrameIndex, effective.CancellationToken, effective.RetainedManagedBytes,
                out image, out int decodedFrameCount);
            string? diagnostic = decoded && container.IsAnimated
                ? "The selected GIF frame was decoded; GIF playback semantics were not retained in the static raster result."
                : decoded ? null : "The requested GIF frame could not be decoded.";
            bool withinLimit = decoded && decodedFrameCount == frameCount && IsDecodedImageWithinLimit(image, effective.MaxDecodedPixels);
            if (!withinLimit) image = null;
            info = new OfficeRasterDecodeInfo(format, frameCount, effective.FrameIndex, withinLimit,
                withinLimit ? diagnostic : "The requested GIF frame could not be decoded within the configured limits.", container);
            return withinLimit;
        }

        if (format == OfficeImageFormat.Png) {
            if (container.IsAnimated) {
                bool decoded = OfficeApngDecoder.TryDecodeFrame(bytes, container, effective.FrameIndex,
                    effective.MaxDecodedPixels, effective.CancellationToken,
                    effective.RetainedManagedBytes, out image);
                if (!decoded) image = null;
                info = new OfficeRasterDecodeInfo(format, frameCount, effective.FrameIndex, decoded,
                    decoded
                        ? "The selected APNG frame was composed; APNG playback semantics were not retained in the static raster result."
                        : "The selected APNG frame could not be decoded within the configured limits.", container);
                return decoded;
            }
        }

        if (format == OfficeImageFormat.Tiff) {
            bool decoded = OfficeTiffCodec.TryDecodePage(bytes, effective.FrameIndex, effective, out image);
            bool callerDecoded = false;
            if (!decoded) decoded = callerDecoded = TryDecodeWithOptionalCodec(bytes, effective, container, out image);
            string? diagnostic = decoded && frameCount > 1
                ? "The selected TIFF page was decoded; remaining pages were not retained in the static raster result."
                : decoded ? null : "The requested TIFF page could not be decoded.";
            info = new OfficeRasterDecodeInfo(format, frameCount, effective.FrameIndex, decoded, diagnostic, container) { UsedCallerCodec = callerDecoded };
            // Inspection lists every page, so the selected page is measured here.
            OfficeRasterFrameInfo page = container.Frames[effective.FrameIndex];
            if (!decoded && !IsWithinPixelLimit(page.Width, page.Height, effective.MaxDecodedPixels)) info.Failure = OfficeRasterDecodeFailure.DecodedLimit;
            SetOrientationEvidence(bytes, effective, info);
            return decoded;
        }

        if (format == OfficeImageFormat.Webp && container.IsAnimated) {
            bool decoded = OfficeWebpCodec.TryDecodeAnimation(bytes, container, effective.FrameIndex, sequence: null,
                effective.RetainedManagedBytes, effective.CancellationToken, out image);
            info = new OfficeRasterDecodeInfo(format, frameCount, effective.FrameIndex, decoded,
                decoded
                    ? "The selected WebP frame was composed; WebP playback semantics were not retained in the static raster result."
                    : "The selected WebP frame could not be decoded within the configured limits.", container);
            return decoded;
        }

        if (format == OfficeImageFormat.Heic) {
            bool decoded = OfficeHeifImageComposer.TryDecode(bytes, effective, out image, out var availability, out string? diagnostic,
                out OfficeImageOrientation sourceOrientation, out bool orientationNormalized, out string? heicColorNote, out byte[]? heicProfile);
            info = new OfficeRasterDecodeInfo(format, 1, 0, decoded,
                diagnostic ?? (decoded ? null : OfficeImageReader.DescribeHeifFailure(bytes, effective.CancellationToken)), container) {
                CodecUnavailableReason = availability.Reason,
                SourceOrientation = sourceOrientation,
                OrientationNormalized = orientationNormalized,
                ColorNote = decoded ? heicColorNote : null,
                KeptColorProfile = decoded ? heicProfile : null,
                UsedCallerCodec = decoded,
                Failure = decoded ? OfficeRasterDecodeFailure.None : availability.IsAvailable ? OfficeRasterDecodeFailure.InvalidOrUnsupported : OfficeRasterDecodeFailure.CodecUnavailable
            };
            return decoded;
        }

        effective.CancellationToken.ThrowIfCancellationRequested();
        bool avifCallerCodecEligible = false;
        string? avifColorNote = null;
        byte[]? avifProfile = null;
        bool success;
        if (inspectedImage != null) {
            image = inspectedImage;
            success = true;
        } else {
            success = format switch {
                OfficeImageFormat.Png => OfficePngReader.TryDecode(
                    bytes, effective.CancellationToken, effective.RetainedManagedBytes, out image, pngValidation, effective.DeepSamples),
                OfficeImageFormat.Jpeg => OfficeJpegCodec.TryDecode(
                    bytes, effective.CancellationToken, effective.RetainedManagedBytes, out image,
                    new OfficeJpegDecodeOptions(highQualityChroma: effective.JpegHighQualityChroma,
                        allowTruncated: effective.JpegAllowTruncatedData, ignoreExifOrientation: !effective.ApplyExifOrientation)),
                OfficeImageFormat.Bmp => OfficeBmpReader.TryDecode(
                    bytes, effective.CancellationToken, effective.RetainedManagedBytes, out image),
                OfficeImageFormat.Webp => OfficeWebpCodec.TryDecode(
                    bytes, effective.CancellationToken, effective.RetainedManagedBytes, out image),
                OfficeImageFormat.JpegXr => OfficeJpegXrDecoder.TryDecode(bytes, effective, out image),
                OfficeImageFormat.Jpeg2000 or OfficeImageFormat.Jpeg2000Codestream => OfficeJpeg2000Decoder.TryDecodeRaster(bytes, effective, out image),
                OfficeImageFormat.Avif => OfficeAvifCodec.TryDecode(bytes, effective, out image, out avifCallerCodecEligible, out avifColorNote, out avifProfile),
                OfficeImageFormat.Icon => OfficeIconDecoder.TryDecode(bytes, effective, out image),
                _ => false
            };
        }
        success = success && IsDecodedImageWithinLimit(image, effective.MaxDecodedPixels);
        // WebP belongs to the managed decoder. A failed VP8/ALPH stream
        // must not become valid merely because a caller codec was supplied.
        // AVIF reaches a caller only after both selected item payloads validate.
        bool usedCallerCodec = false;
        if (!success && format != OfficeImageFormat.Webp && format != OfficeImageFormat.JpegXr &&
            (format != OfficeImageFormat.Avif || avifCallerCodecEligible))
            success = usedCallerCodec = TryDecodeWithOptionalCodec(bytes, effective, container, out image);
        if (!success) image = null;
        info = new OfficeRasterDecodeInfo(format, frameCount, effective.FrameIndex, success,
            success ? null : (format == OfficeImageFormat.Avif ? OfficeImageReader.DescribeHeifFailure(bytes, effective.CancellationToken) : null) ??
                "Raster bytes are not supported by the managed decoder subset or exceed configured limits.", container) { UsedCallerCodec = usedCallerCodec, ColorNote = success && !usedCallerCodec ? avifColorNote : null, KeptColorProfile = success && !usedCallerCodec ? avifProfile : null };
        SetOrientationEvidence(bytes, effective, info);
        return success;
    }

    private static bool IsDecodedImageWithinLimit(OfficeRasterImage? image, long maximumPixels) =>
        image != null && IsWithinPixelLimit(image.Width, image.Height, maximumPixels);

    private static void SetOrientationEvidence(byte[] bytes, OfficeRasterDecodeOptions options, OfficeRasterDecodeInfo info) {
        OfficeImageOrientation orientation = OfficeImageOrientation.Normal;
        if (info.Format == OfficeImageFormat.Tiff) orientation = info.SelectedFrame?.Orientation ?? OfficeImageOrientation.Normal;
        else if (info.Format == OfficeImageFormat.Jpeg) OfficeImageOrientationNormalizer.TryRead(bytes, options.CancellationToken, out orientation);
        info.SourceOrientation = orientation;
        info.OrientationNormalized = info.Succeeded && !info.UsedCallerCodec && options.ApplyExifOrientation &&
            !(info.Format == OfficeImageFormat.Tiff && options.IgnoreTiffOrientation) && orientation != OfficeImageOrientation.Normal;
    }

}
