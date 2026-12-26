using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

/// <summary>Outcome of a placement-aware encoded-image optimization request.</summary>
public enum OfficeImageOptimizationStatus {
    /// <summary>The encoded image was resized or converted.</summary>
    Optimized,
    /// <summary>The original already fit the requested placement.</summary>
    AlreadySuitable,
    /// <summary>The source format is intentionally not rewritten by the managed optimizer.</summary>
    UnsupportedFormat,
    /// <summary>The source bytes could not be decoded safely.</summary>
    DecodeFailed,
    /// <summary>The candidate was not smaller, so the original bytes were retained.</summary>
    OriginalWasSmaller
}

/// <summary>Placement-derived policy for resizing and re-encoding an image.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeImageOptimizationRequest {
    private int _targetPixelWidth;
    private int _targetPixelHeight;
    private int _jpegQuality = 85;
    private double? _outputDpiX;
    private double? _outputDpiY;

    /// <summary>Optimization mode. Downsample preserves the existing no-unnecessary-rewrite behavior.</summary>
    public OfficeImageOptimizationMode Mode { get; set; } = OfficeImageOptimizationMode.Downsample;

    /// <summary>Creates an optimization request for a target pixel bounding box.</summary>
    public OfficeImageOptimizationRequest(int targetPixelWidth, int targetPixelHeight) {
        TargetPixelWidth = targetPixelWidth;
        TargetPixelHeight = targetPixelHeight;
    }

    /// <summary>Maximum required output width in pixels.</summary>
    public int TargetPixelWidth {
        get => _targetPixelWidth;
        set {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value, nameof(TargetPixelWidth));
            _targetPixelWidth = value;
        }
    }

    /// <summary>Maximum required output height in pixels.</summary>
    public int TargetPixelHeight {
        get => _targetPixelHeight;
        set {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(value, nameof(TargetPixelHeight));
            _targetPixelHeight = value;
        }
    }

    /// <summary>Allows enlarging source pixels when the placement is larger than the source.</summary>
    public bool AllowUpscaling { get; set; }

    /// <summary>Preserves the source aspect ratio within the requested pixel bounds.</summary>
    public bool PreserveAspectRatio { get; set; } = true;

    /// <summary>Sampling mode used when dimensions change.</summary>
    public OfficeRasterResamplingMode ResamplingMode { get; set; } = OfficeRasterResamplingMode.Bilinear;

    /// <summary>Color space used while filtering resized pixels.</summary>
    public OfficeRasterResamplingColorSpace ResamplingColorSpace { get; set; } = OfficeRasterResamplingColorSpace.EncodedSrgb;

    /// <summary>Optional PNG, JPEG, TIFF, or WebP output override. Null preserves JPEG and otherwise emits PNG.</summary>
    public OfficeImageFormat? OutputFormat { get; set; }

    /// <summary>
    /// Optional horizontal output resolution. Null preserves source DPI. Values outside the selected
    /// destination format's metadata range are clamped to its nearest representable limit.
    /// </summary>
    public double? OutputDpiX {
        get => _outputDpiX;
        set {
            ValidateOutputDpi(value, nameof(OutputDpiX));
            _outputDpiX = value;
        }
    }

    /// <summary>
    /// Optional vertical output resolution. Null preserves source DPI. Values outside the selected
    /// destination format's metadata range are clamped to its nearest representable limit.
    /// </summary>
    public double? OutputDpiY {
        get => _outputDpiY;
        set {
            ValidateOutputDpi(value, nameof(OutputDpiY));
            _outputDpiY = value;
        }
    }

    /// <summary>PNG compression used when optimized output is PNG.</summary>
    public OfficePngCompression PngCompression { get; set; } = OfficePngCompression.Optimal;

    /// <summary>JPEG quality from 1 through 100.</summary>
    public int JpegQuality {
        get => _jpegQuality;
        set {
            if (value < 1 || value > 100) throw new ArgumentOutOfRangeException(nameof(JpegQuality));
            _jpegQuality = value;
        }
    }

    /// <summary>JPEG chroma subsampling used for optimized output.</summary>
    public OfficeJpegSubsampling JpegSubsampling { get; set; } = OfficeJpegSubsampling.Y420;

    /// <summary>Writes progressive JPEG scans when optimized output is JPEG.</summary>
    public bool JpegProgressive { get; set; }

    /// <summary>Builds image-specific Huffman tables when optimized output is JPEG.</summary>
    public bool JpegOptimizeHuffman { get; set; }

    /// <summary>Background used when explicit JPEG output flattens alpha.</summary>
    public OfficeColor JpegBackground { get; set; } = OfficeColor.White;

    /// <summary>TIFF strip compression used when optimized output is TIFF.</summary>
    public OfficeTiffCompression TiffCompression { get; set; } = OfficeTiffCompression.PackBits;

    /// <summary>TIFF predictor applied when the selected compression supports it.</summary>
    public OfficeTiffPredictor TiffPredictor { get; set; } = OfficeTiffPredictor.Horizontal;

    /// <summary>Keeps original bytes when the candidate would be the same size or larger.</summary>
    public bool KeepOriginalWhenNotSmaller { get; set; } = true;

    /// <summary>Metadata behavior used when new image bytes are encoded.</summary>
    public OfficeImageMetadataPolicy MetadataPolicy { get; set; } = OfficeImageMetadataPolicy.Preserve;

    /// <summary>Source categories copied when <see cref="MetadataPolicy"/> is selective.</summary>
    public OfficeImageMetadataKinds MetadataSelection { get; set; } = OfficeImageMetadataKinds.All;

    private static void ValidateOutputDpi(double? value, string paramName) {
        if (value.HasValue && (value.Value <= 0D || double.IsNaN(value.Value) || double.IsInfinity(value.Value))) {
            throw new ArgumentOutOfRangeException(paramName, "Output DPI must be finite and greater than zero.");
        }
    }
}

/// <summary>Immutable result of encoded-image optimization.</summary>
public sealed class OfficeImageOptimizationResult {
    private readonly byte[] _bytes;

    internal OfficeImageOptimizationResult(
        byte[] bytes,
        OfficeImageOptimizationStatus status,
        OfficeImageInfo original,
        OfficeImageInfo final,
        OfficeImageMetadataReport metadata,
        bool takeOwnership) {
        _bytes = takeOwnership ? bytes : (byte[])bytes.Clone();
        Status = status;
        Original = original;
        Final = final;
        Metadata = metadata;
    }

    /// <summary>Resulting encoded bytes.</summary>
    public byte[] Bytes => (byte[])_bytes.Clone();
    /// <summary>Optimization outcome.</summary>
    public OfficeImageOptimizationStatus Status { get; }
    /// <summary>Original image metadata.</summary>
    public OfficeImageInfo Original { get; }
    /// <summary>Final encoded image metadata.</summary>
    public OfficeImageInfo Final { get; }
    /// <summary>Metadata preservation and loss evidence for this result.</summary>
    public OfficeImageMetadataReport Metadata { get; }
    /// <summary>Whether the result contains newly encoded bytes.</summary>
    public bool Changed => Status == OfficeImageOptimizationStatus.Optimized;
    /// <summary>Signed encoded-byte reduction.</summary>
    public long BytesSaved => OriginalEncodedLength - FinalEncodedLength;
    /// <summary>Original encoded byte length.</summary>
    public long OriginalEncodedLength { get; internal set; }
    /// <summary>Final encoded byte length.</summary>
    public long FinalEncodedLength => _bytes.LongLength;
}

/// <summary>Shared dependency-free placement-aware encoded-image optimizer.</summary>
public static class OfficeImageOptimizer {
    private static readonly byte[] JpegExifPrefix = { (byte)'E', (byte)'x', (byte)'i', (byte)'f', 0, 0 };
    private static readonly byte[] JpegXmpPrefix =
        System.Text.Encoding.ASCII.GetBytes("http://ns.adobe.com/xap/1.0/\0");

    /// <summary>
    /// Resizes managed static raster input for a known placement and emits PNG, JPEG, TIFF, or WebP.
    /// Animated input is rejected so optimization never silently discards frames.
    /// </summary>
    /// <param name="encodedBytes">Encoded source image.</param>
    /// <param name="request">Placement-derived resize and encoding policy.</param>
    /// <param name="fileName">Optional file name used as a format hint.</param>
    /// <param name="cancellationToken">Cancels decoding, resampling, and encoding.</param>
    /// <exception cref="ArgumentException">The encoded input exceeds the managed size limit.</exception>
    public static OfficeImageOptimizationResult Optimize(byte[] encodedBytes, OfficeImageOptimizationRequest request, string? fileName = null,
        System.Threading.CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(encodedBytes);
        ArgumentNullException.ThrowIfNull(request);
        cancellationToken.ThrowIfCancellationRequested();
        ValidateRequest(request);
        ValidateInputLength(encodedBytes.Length);
        bool removesMetadata = request.MetadataPolicy != OfficeImageMetadataPolicy.Preserve;
        bool appendedDataRemoved = false;
        byte[] picture = encodedBytes;
        bool identified = OfficeImageReader.TryIdentify(encodedBytes, fileName, out OfficeImageInfo original);
        // A PNG with anything after its end is not recognized, or only by its file name and without a size. JPEG and GIF files only fail to decode.
        if (removesMetadata && (!identified || original.Width == 0) && encodedBytes.AsSpan().StartsWith(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }) &&
            OfficeImageMetadataInspector.TryRemoveAppendedData(encodedBytes, OfficeImageFormat.Png, cancellationToken, out byte[] png) &&
            OfficeImageReader.TryIdentify(png, fileName, out OfficeImageInfo pngInfo)) {
            picture = png;
            original = pngInfo;
            identified = appendedDataRemoved = true;
        }
        if (!identified) {
            return Result(encodedBytes, OfficeImageOptimizationStatus.UnsupportedFormat, new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0), new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0), EmptyMetadata(request.MetadataPolicy));
        }

        if (!IsSupportedInputFormat(original.Format)) {
            OfficeImageMetadataSnapshot unsupportedMetadata = OfficeImageMetadataInspector.Inspect(
                encodedBytes, original.Format);
            OfficeImageMetadataKinds unsupportedRequested = ResolveRequestedMetadata(
                unsupportedMetadata.Kinds, request);
            return Result(encodedBytes, OfficeImageOptimizationStatus.UnsupportedFormat, original, original,
                MetadataReport(request, unsupportedMetadata.Kinds, unsupportedRequested, unsupportedMetadata.Kinds,
                    OfficeImageMetadataKinds.None, policyApplied: false),
                retainedManagedBytes: GetRetainedMetadataBytes(unsupportedMetadata));
        }

        var decodeOptions = new OfficeRasterDecodeOptions {
            FrameLossPolicy = OfficeRasterFrameLossPolicy.RejectMultipleFrames,
            CancellationToken = cancellationToken,
            RetainedManagedBytes = appendedDataRemoved ? encodedBytes.LongLength : 0L,
            DeepSamples = new OfficeDeepSamples()
        };
        if (!OfficeRasterImageDecoder.TryDecode(picture, decodeOptions, out OfficeRasterImage? decoded, out _) && removesMetadata && !appendedDataRemoved &&
            OfficeImageMetadataInspector.TryRemoveAppendedData(encodedBytes, original.Format, cancellationToken, out picture)) {
            decodeOptions.RetainedManagedBytes = encodedBytes.LongLength;
            appendedDataRemoved = OfficeRasterImageDecoder.TryDecode(picture, decodeOptions, out decoded, out _);
        }
        if (decoded == null) {
            OfficeImageMetadataSnapshot failedMetadata = InspectMetadata(encodedBytes, encodedBytes, original.Format, 0L, request, cancellationToken);
            OfficeImageMetadataKinds failedRequested = ResolveRequestedMetadata(failedMetadata.Kinds, request);
            return Result(encodedBytes, OfficeImageOptimizationStatus.DecodeFailed, original, original,
                MetadataReport(request, failedMetadata.Kinds, failedRequested, failedMetadata.Kinds,
                    OfficeImageMetadataKinds.None, policyApplied: false),
                retainedManagedBytes: GetRetainedMetadataBytes(failedMetadata));
        }

        // A JPEG shows its main picture whatever follows it, so what a new file would leave out has to be looked up.
        long appendedBytes = encodedBytes.LongLength - OfficeImageMetadataInspector.FindPictureEnd(encodedBytes, original.Format, cancellationToken, out _);
        appendedDataRemoved |= removesMetadata && appendedBytes > 0L;
        OfficeImageOrientation appliedOrientation = OfficeImageOrientation.Normal;
        if (removesMetadata && original.Format is OfficeImageFormat.Png or OfficeImageFormat.Webp) {
            // Decoding already turns JPEG and TIFF pictures. The others rely on a tag that no rewritten file keeps, even when it is selected.
            appliedOrientation = OfficeImageMetadataInspector.Inspect(picture, original.Format).Orientation;
            decoded = OfficeRasterOrientation.ApplyInPlace(decoded, appliedOrientation, cancellationToken);
        }
        ResolveDimensions(decoded.Width, decoded.Height, request, out int width, out int height);
        if (request.Mode == OfficeImageOptimizationMode.Recompress) {
            width = decoded.Width;
            height = decoded.Height;
        }
        long anticipatedRasterBytes = decoded.PixelBuffer.LongLength + 24L;
        if (width != decoded.Width || height != decoded.Height) {
            anticipatedRasterBytes = checked(
                anticipatedRasterBytes + checked((long)width * height * 4L) + 24L);
        }
        OfficeImageMetadataSnapshot metadata = InspectMetadata(encodedBytes, picture, original.Format, anticipatedRasterBytes, request, cancellationToken);
        OfficeImageMetadataKinds requestedMetadata = ResolveRequestedMetadata(metadata.Kinds, request);
        OfficeImageFormat outputFormat = ResolveOutputFormat(original.Format, request.OutputFormat);
        bool metadataRewriteRequired = (metadata.Kinds & ~requestedMetadata) != OfficeImageMetadataKinds.None;
        bool explicitResolutionRewrite = request.OutputDpiX.HasValue || request.OutputDpiY.HasValue;
        bool rewriteRequired = metadataRewriteRequired || explicitResolutionRewrite || appendedDataRemoved;
        int sourceBits = original.Format == OfficeImageFormat.Png ? picture[24]
            : original.Format == OfficeImageFormat.Jpeg ? original.JpegSampleBits : decodeOptions.DeepSamples.SourceBits;
        // New files have eight bits per channel, so a deeper picture is only written again when something else has to change.
        bool keepsDepth = sourceBits > 8 && request.OutputFormat == null;
        bool recompressJpeg = request.Mode != OfficeImageOptimizationMode.Downsample && outputFormat == OfficeImageFormat.Jpeg;
        if (width == decoded.Width && height == decoded.Height && (outputFormat == original.Format || keepsDepth) && !rewriteRequired && !recompressJpeg) {
            return Result(encodedBytes, OfficeImageOptimizationStatus.AlreadySuitable, original, original,
                MetadataReport(request, metadata.Kinds, requestedMetadata, metadata.Kinds, OfficeImageMetadataKinds.None),
                retainedManagedBytes: decoded.PixelBuffer.LongLength + 24L + GetRetainedMetadataBytes(metadata));
        }

        ResolveMetadataForOutput(original.Format, outputFormat, metadata, requestedMetadata,
            orientationApplied: original.Format is OfficeImageFormat.Jpeg or OfficeImageFormat.Tiff || appliedOrientation != OfficeImageOrientation.Normal,
            out OfficeJpegMetadata jpegMetadata, out OfficeImageMetadataKinds preservedMetadata,
            out OfficeImageMetadataKinds normalizedMetadata);
        var notes = new List<OfficeDiagnostic>();
        if (sourceBits > 8) {
            notes.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.ContentApproximated, OfficeDiagnosticSeverity.Warning,
                OfficeDeepSamples.ReducedMessage(sourceBits), format: "OfficeIMO.Drawing"));
        }
        if (appendedBytes > 0L) {
            notes.Add(new OfficeDiagnostic("IMAGE_APPENDED_DATA_REMOVED", OfficeDiagnosticSeverity.Information,
                $"{appendedBytes} bytes after the end of the main picture were removed. They can hold further pictures, a gain or depth map, or a video.",
                format: "OfficeIMO.Drawing.ImageMetadata"));
        }
        if (removesMetadata) {
            // Unless the output keeps the color profile, the picture would show other colors, so its pixels take over what the profile says.
            if ((metadata.Kinds & ~preservedMetadata & OfficeImageMetadataKinds.Icc) != 0 &&
                !TryConvertToSrgb(decoded, metadata.Icc ?? ReadColorProfile(picture, original.Format, cancellationToken), cancellationToken)) {
                notes.Add(new OfficeDiagnostic("IMAGE_COLOR_PROFILE_NOT_APPLIED", OfficeDiagnosticSeverity.Warning,
                    "The color profile was removed, but the colors could not be converted to sRGB and can look different.",
                    format: "OfficeIMO.Drawing.ImageMetadata"));
            }
        }
        bool orientationSwapsAxes = appliedOrientation >= OfficeImageOrientation.Transpose ||
            OfficeImageOrientationNormalizer.TryRead(picture, out OfficeImageOrientation orientation) && orientation >= OfficeImageOrientation.Transpose;
        picture = encodedBytes; // releases the copy without appended data, so resizing and encoding have its memory
        long retainedResamplingBytes = checked(
            encodedBytes.LongLength + 24L + GetRetainedMetadataBytes(metadata));
        int maximumDimension = OfficeRasterImageEncoder.GetMaximumDimension(ToExportFormat(outputFormat));
        if (removesMetadata && Math.Max(width, height) > maximumDimension) {
            return TooLargeToRewrite(encodedBytes, original, request, metadata, requestedMetadata,
                $"{outputFormat} pictures can have at most {maximumDimension} pixels per side.");
        }
        OfficeRasterImage candidateImage;
        try {
            candidateImage = width == decoded.Width && height == decoded.Height
                ? decoded
                : OfficeRasterResampler.Resize(
                    decoded, width, height, request.ResamplingMode, request.ResamplingColorSpace,
                    retainedResamplingBytes, cancellationToken);
        } catch (Exception exception) when (removesMetadata && IsSizeLimit(exception)) {
            return TooLargeToRewrite(encodedBytes, original, request, metadata, requestedMetadata, exception.Message);
        }
        double physicalDpiX = metadata.PhysicalDpiX ?? original.DpiX;
        double physicalDpiY = metadata.PhysicalDpiY ?? original.DpiY;
        double sourceDpiX = orientationSwapsAxes ? physicalDpiY : physicalDpiX;
        double sourceDpiY = orientationSwapsAxes ? physicalDpiX : physicalDpiY;
        OfficeImageExportFormat exportFormat = ToExportFormat(outputFormat);
        double dpiX = OfficeRasterImageEncoder.NormalizeDpi(exportFormat, request.OutputDpiX ?? sourceDpiX);
        double dpiY = OfficeRasterImageEncoder.NormalizeDpi(exportFormat, request.OutputDpiY ?? sourceDpiY);
        if ((explicitResolutionRewrite || orientationSwapsAxes) && outputFormat == OfficeImageFormat.Jpeg &&
            metadata.ExifContainsResolution && jpegMetadata.ExifBuffer is byte[] copiedExif) {
            if (OfficeExifMetadataEditor.TryRewritePhysicalResolution(copiedExif, dpiX, dpiY, out byte[] rewrittenExif)) {
                jpegMetadata = OfficeJpegMetadata.FromOwned(
                    rewrittenExif, jpegMetadata.XmpBuffer, jpegMetadata.IccBuffer);
                normalizedMetadata |= OfficeImageMetadataKinds.Resolution;
            } else {
                jpegMetadata = OfficeJpegMetadata.FromOwned(
                    null, jpegMetadata.XmpBuffer, jpegMetadata.IccBuffer);
                preservedMetadata &= ~OfficeImageMetadataKinds.Exif;
            }
        }
        bool writeResolution = explicitResolutionRewrite ||
                               ((requestedMetadata & OfficeImageMetadataKinds.Resolution) != 0 &&
                                metadata.PhysicalDpiX.HasValue && metadata.PhysicalDpiY.HasValue &&
                                !metadata.HasUnitlessResolution);
        long retainedEncodingBytes = encodedBytes.LongLength + 24L +
                                     GetAdditionalRetainedMetadataBytes(metadata, jpegMetadata);
        if (!ReferenceEquals(candidateImage, decoded)) {
            retainedEncodingBytes = checked(
                retainedEncodingBytes + decoded.PixelBuffer.LongLength + 24L);
        }
        byte[] candidate;
        try {
            candidate = Encode(candidateImage, outputFormat, request, jpegMetadata,
                writeResolution, dpiX, dpiY, retainedEncodingBytes, cancellationToken);
        } catch (Exception exception) when (removesMetadata && IsSizeLimit(exception)) {
            return TooLargeToRewrite(encodedBytes, original, request, metadata, requestedMetadata, exception.Message);
        }
        OfficeImageInfo final = OfficeImageReader.Identify(candidate);
        if (request.KeepOriginalWhenNotSmaller && !rewriteRequired &&
            candidate.LongLength >= encodedBytes.LongLength) {
            long retainedManagedBytes = decoded.PixelBuffer.LongLength + 24L + candidate.LongLength + 24L;
            if (!ReferenceEquals(candidateImage, decoded)) {
                retainedManagedBytes = checked(
                    retainedManagedBytes + candidateImage.PixelBuffer.LongLength + 24L);
            }
            retainedManagedBytes = checked(retainedManagedBytes + GetRetainedMetadataBytes(metadata));
            return Result(encodedBytes, OfficeImageOptimizationStatus.OriginalWasSmaller, original, original,
                MetadataReport(request, metadata.Kinds, requestedMetadata, metadata.Kinds, OfficeImageMetadataKinds.None),
                retainedManagedBytes: retainedManagedBytes);
        }

        return Result(candidate, OfficeImageOptimizationStatus.Optimized, original, final,
            MetadataReport(request, metadata.Kinds, requestedMetadata, preservedMetadata, normalizedMetadata, notes: notes),
            encodedBytes.LongLength, takeOwnership: true);
    }

    private static bool IsSizeLimit(Exception exception) =>
        exception is ArgumentException and not ArgumentOutOfRangeException or FormatException or OverflowException;

    /// <summary>Returns the original with its metadata, so a caller that asked for removal sees that it did not happen.</summary>
    private static OfficeImageOptimizationResult TooLargeToRewrite(byte[] encodedBytes, OfficeImageInfo original, OfficeImageOptimizationRequest request,
        OfficeImageMetadataSnapshot metadata, OfficeImageMetadataKinds requestedMetadata, string reason) =>
        Result(encodedBytes, OfficeImageOptimizationStatus.DecodeFailed, original, original,
            MetadataReport(request, metadata.Kinds, requestedMetadata, metadata.Kinds, OfficeImageMetadataKinds.None, policyApplied: false, notes: [
                new OfficeDiagnostic("IMAGE_TOO_LARGE_TO_REWRITE", OfficeDiagnosticSeverity.Warning,
                    "The image was returned unchanged with its metadata because it is too large to save again: " + reason,
                    format: "OfficeIMO.Drawing.ImageMetadata")
            ]),
            retainedManagedBytes: GetRetainedMetadataBytes(metadata));

    private static OfficeImageOptimizationResult Result(
        byte[] bytes,
        OfficeImageOptimizationStatus status,
        OfficeImageInfo original,
        OfficeImageInfo final,
        OfficeImageMetadataReport metadata,
        long? originalLength = null,
        bool takeOwnership = false,
        long retainedManagedBytes = 0L) {
        if (!takeOwnership &&
            !IsUnchangedResultWorkingSetWithinLimit(bytes.LongLength, retainedManagedBytes)) {
            throw new ArgumentException(
                "The unchanged optimization result exceeds managed working-set limits.", nameof(bytes));
        }
        if (takeOwnership && originalLength.HasValue &&
            !IsChangedResultWorkingSetWithinLimit(originalLength.Value, bytes.LongLength)) {
            throw new ArgumentException(
                "The changed optimization result exceeds managed working-set limits.", nameof(bytes));
        }
        return new OfficeImageOptimizationResult(bytes, status, original, final, metadata, takeOwnership) {
            OriginalEncodedLength = originalLength ?? bytes.LongLength
        };
    }

    private static bool IsSupportedInputFormat(OfficeImageFormat format) =>
        format == OfficeImageFormat.Png ||
        format == OfficeImageFormat.Jpeg ||
        format == OfficeImageFormat.Gif ||
        format == OfficeImageFormat.Bmp ||
        format == OfficeImageFormat.Tiff ||
        format == OfficeImageFormat.Webp;

    internal static void ValidateInputLength(int length) {
        if (length < 0 || length > OfficeRasterGuards.MaxEncodedBytes ||
            !IsUnchangedResultWorkingSetWithinLimit(length, retainedManagedBytes: 0L)) {
            throw new ArgumentException(
                "Encoded image input exceeds the managed size limit.", nameof(length));
        }
    }

    internal static bool IsUnchangedResultWorkingSetWithinLimit(
        long encodedBytes,
        long retainedManagedBytes) {
        try {
            if (encodedBytes < 0L || retainedManagedBytes < 0L) return false;
            long peakBytes = checked(
                encodedBytes + 24L + encodedBytes + 24L + encodedBytes + 24L + retainedManagedBytes);
            return peakBytes <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    internal static bool IsChangedResultWorkingSetWithinLimit(
        long originalEncodedBytes,
        long finalEncodedBytes) {
        try {
            if (originalEncodedBytes < 0L || finalEncodedBytes < 0L) return false;
            long peakBytes = checked(
                originalEncodedBytes + 24L + finalEncodedBytes + 24L + finalEncodedBytes + 24L);
            return peakBytes <= OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    private static long GetRetainedMetadataBytes(OfficeImageMetadataSnapshot metadata) {
        long bytes = 0L;
        if (metadata.Exif != null) bytes = checked(bytes + metadata.Exif.LongLength + 24L);
        if (metadata.Xmp != null) bytes = checked(bytes + metadata.Xmp.LongLength + 24L);
        if (metadata.Icc != null) bytes = checked(bytes + metadata.Icc.LongLength + 24L);
        return bytes;
    }

    private static long GetAdditionalRetainedMetadataBytes(
        OfficeImageMetadataSnapshot metadata,
        OfficeJpegMetadata outputMetadata) {
        long bytes = 0L;
        if (metadata.Exif != null && !ReferenceEquals(metadata.Exif, outputMetadata.ExifBuffer)) {
            bytes = checked(bytes + metadata.Exif.LongLength + 24L);
        }
        if (metadata.Xmp != null && !ReferenceEquals(metadata.Xmp, outputMetadata.XmpBuffer)) {
            bytes = checked(bytes + metadata.Xmp.LongLength + 24L);
        }
        if (metadata.Icc != null && !ReferenceEquals(metadata.Icc, outputMetadata.IccBuffer)) {
            bytes = checked(bytes + metadata.Icc.LongLength + 24L);
        }
        return bytes;
    }

    private static void ResolveDimensions(int sourceWidth, int sourceHeight, OfficeImageOptimizationRequest request, out int width, out int height) {
        if (!request.PreserveAspectRatio) {
            width = request.AllowUpscaling ? request.TargetPixelWidth : Math.Min(sourceWidth, request.TargetPixelWidth);
            height = request.AllowUpscaling ? request.TargetPixelHeight : Math.Min(sourceHeight, request.TargetPixelHeight);
            return;
        }

        double scale = Math.Min(request.TargetPixelWidth / (double)sourceWidth, request.TargetPixelHeight / (double)sourceHeight);
        if (!request.AllowUpscaling) scale = Math.Min(scale, 1D);
        width = Math.Max(1, (int)Math.Round(sourceWidth * scale));
        height = Math.Max(1, (int)Math.Round(sourceHeight * scale));
    }

    private static OfficeImageFormat ResolveOutputFormat(OfficeImageFormat source, OfficeImageFormat? requested) {
        OfficeImageFormat format = requested ?? (source == OfficeImageFormat.Jpeg ? OfficeImageFormat.Jpeg : OfficeImageFormat.Png);
        if (format != OfficeImageFormat.Png &&
            format != OfficeImageFormat.Jpeg &&
            format != OfficeImageFormat.Tiff &&
            format != OfficeImageFormat.Webp) {
            throw new ArgumentOutOfRangeException(nameof(requested), "Managed optimization output must be PNG, JPEG, TIFF, or WebP.");
        }
        return format;
    }

    private static byte[] Encode(
        OfficeRasterImage image,
        OfficeImageFormat format,
        OfficeImageOptimizationRequest request,
        OfficeJpegMetadata jpegMetadata,
        bool writeResolution,
        double dpiX,
        double dpiY,
        long retainedManagedBytes,
        System.Threading.CancellationToken cancellationToken) {
        OfficeImageExportFormat exportFormat = ToExportFormat(format);
        var options = new OfficeRasterEncodingOptions {
            Resolution = new OfficeImageResolution(dpiX, dpiY),
            WriteResolutionMetadata = writeResolution,
            Png = new OfficePngEncodeOptions {
                Compression = request.PngCompression
            },
            Jpeg = new OfficeJpegEncodeOptions {
                Quality = request.JpegQuality,
                Subsampling = request.JpegSubsampling,
                Progressive = request.JpegProgressive,
                OptimizeHuffman = request.JpegOptimizeHuffman,
                Background = request.JpegBackground,
                Metadata = jpegMetadata,
                WriteJfifHeader = writeResolution,
                RetainedManagedBytes = retainedManagedBytes
            },
            Tiff = new OfficeTiffEncodeOptions {
                Compression = request.TiffCompression,
                Predictor = request.TiffPredictor
            }
        };
        return OfficeRasterImageEncoder.Encode(image, exportFormat, options,
            OfficeRasterGuards.MaxEncodedBytes, cancellationToken,
            exportFormat == OfficeImageExportFormat.Jpeg ? 0L : retainedManagedBytes);
    }

    private static OfficeImageExportFormat ToExportFormat(OfficeImageFormat format) => format switch {
        OfficeImageFormat.Png => OfficeImageExportFormat.Png,
        OfficeImageFormat.Jpeg => OfficeImageExportFormat.Jpeg,
        OfficeImageFormat.Tiff => OfficeImageExportFormat.Tiff,
        OfficeImageFormat.Webp => OfficeImageExportFormat.Webp,
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

    private static void ValidateRequest(OfficeImageOptimizationRequest request) {
        if (request.Mode < OfficeImageOptimizationMode.Downsample || request.Mode > OfficeImageOptimizationMode.DownsampleAndRecompress) {
            throw new ArgumentOutOfRangeException(nameof(request.Mode));
        }
        OfficeRasterResampler.ValidateMode(request.ResamplingMode, nameof(request.ResamplingMode));
        if (request.ResamplingColorSpace < OfficeRasterResamplingColorSpace.EncodedSrgb ||
            request.ResamplingColorSpace > OfficeRasterResamplingColorSpace.LinearLight) {
            throw new ArgumentOutOfRangeException(nameof(request.ResamplingColorSpace));
        }
        if (request.TiffPredictor < OfficeTiffPredictor.None ||
            request.TiffPredictor > OfficeTiffPredictor.Horizontal) {
            throw new ArgumentOutOfRangeException(nameof(request.TiffPredictor));
        }
        if (request.MetadataPolicy < OfficeImageMetadataPolicy.Preserve ||
            request.MetadataPolicy > OfficeImageMetadataPolicy.SelectiveCopy) {
            throw new ArgumentOutOfRangeException(nameof(request.MetadataPolicy));
        }
        if ((request.MetadataSelection & ~OfficeImageMetadataKinds.All) != 0) {
            throw new ArgumentOutOfRangeException(nameof(request.MetadataSelection));
        }
    }

    private static byte[]? ReadColorProfile(byte[] picture, OfficeImageFormat format, System.Threading.CancellationToken cancellationToken) {
        try {
            return OfficeImageMetadata.ReadIdentified(picture, format, picture.LongLength, cancellationToken).IccProfile;
        } catch (Exception exception) when (exception is FormatException or ArgumentException or OverflowException or NotSupportedException or IOException or InvalidDataException) {
            return null;
        }
    }

    /// <summary>Converts the pixels in place. Returns false, with the pixels unchanged, when the profile does not describe RGB colors or is not supported.</summary>
    private static bool TryConvertToSrgb(OfficeRasterImage image, byte[]? profileBytes, System.Threading.CancellationToken cancellationToken) {
        if (profileBytes == null || profileBytes.Length > OfficeIccRasterConversionOptions.MaxProfileBytesCeiling || !IsRgbIccProfile(profileBytes) ||
            !OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile) || profile == null || profile.ComponentCount != 3) return false;
        var components = new double[3];
        // Most profiles describe sRGB itself, where converting would only cost time and rounding.
        bool isSrgb = true;
        for (int sample = 0; sample < 125 + 3 * 256; sample++) {
            // Mixed colors check how the channels combine, then every level of each channel checks its whole curve.
            int red = sample / 25 * 255 / 4, green = sample / 5 % 5 * 255 / 4, blue = sample % 5 * 255 / 4;
            if (sample >= 125) {
                int channel = (sample - 125) / 256, level = (sample - 125) % 256;
                red = channel == 0 ? level : 0; green = channel == 1 ? level : 0; blue = channel == 2 ? level : 0;
            }
            components[0] = red / 255D; components[1] = green / 255D; components[2] = blue / 255D;
            if (!profile.TryConvert(components, OfficeIccRenderingIntent.RelativeColorimetric, out OfficeColor color)) return false;
            isSrgb &= Math.Abs(color.R - red) <= 1 && Math.Abs(color.G - green) <= 1 && Math.Abs(color.B - blue) <= 1;
        }
        if (isSrgb) return true;
        byte[] pixels = image.PixelBuffer;
        // Neighbouring pixels repeat colors, so a small table of recent results saves most conversions.
        var keys = new int[1 << 16];
        var colors = new OfficeColor[1 << 16];
        for (int offset = 0; offset < pixels.Length; offset += 4) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            int key = pixels[offset] << 16 | pixels[offset + 1] << 8 | pixels[offset + 2];
            int slot = (int)((uint)(key * -1640531527) >> 16);
            if (keys[slot] != key + 1) {
                components[0] = pixels[offset] / 255D; components[1] = pixels[offset + 1] / 255D; components[2] = pixels[offset + 2] / 255D;
                if (!profile.TryConvert(components, OfficeIccRenderingIntent.RelativeColorimetric, out colors[slot])) colors[slot] = OfficeColor.FromRgb(pixels[offset], pixels[offset + 1], pixels[offset + 2]);
                keys[slot] = key + 1;
            }
            pixels[offset] = colors[slot].R; pixels[offset + 1] = colors[slot].G; pixels[offset + 2] = colors[slot].B;
        }
        return true;
    }

    /// <summary>Reads the metadata of the main picture. Content that is only unlisted also counts in the data after it.</summary>
    private static OfficeImageMetadataSnapshot InspectMetadata(byte[] encodedBytes, byte[] picture, OfficeImageFormat format, long retainedManagedBytes,
        OfficeImageOptimizationRequest request, System.Threading.CancellationToken cancellationToken) {
        OfficeImageMetadataSnapshot metadata = OfficeImageMetadataInspector.Inspect(picture, format, retainedManagedBytes);
        if (request.MetadataPolicy != OfficeImageMetadataPolicy.Preserve) {
            metadata.Kinds |= OfficeImageMetadataInspector.FindUnlisted(encodedBytes, format, cancellationToken);
        }
        return metadata;
    }

    private static OfficeImageMetadataKinds ResolveRequestedMetadata(
        OfficeImageMetadataKinds source,
        OfficeImageOptimizationRequest request) => request.MetadataPolicy switch {
            OfficeImageMetadataPolicy.Preserve => source,
            OfficeImageMetadataPolicy.Strip => OfficeImageMetadataKinds.None,
            OfficeImageMetadataPolicy.SelectiveCopy => source & request.MetadataSelection,
            _ => throw new ArgumentOutOfRangeException(nameof(request.MetadataPolicy))
        };

    private static void ResolveMetadataForOutput(
        OfficeImageFormat sourceFormat,
        OfficeImageFormat outputFormat,
        OfficeImageMetadataSnapshot source,
        OfficeImageMetadataKinds requested,
        bool orientationApplied,
        out OfficeJpegMetadata jpeg,
        out OfficeImageMetadataKinds preserved,
        out OfficeImageMetadataKinds normalized) {
        byte[]? exif = null;
        byte[]? xmp = null;
        byte[]? icc = null;
        preserved = source.PhysicalDpiX.HasValue && source.PhysicalDpiY.HasValue && !source.HasUnitlessResolution
            ? requested & OfficeImageMetadataKinds.Resolution
            : OfficeImageMetadataKinds.None;
        normalized = OfficeImageMetadataKinds.None;
        if (sourceFormat == OfficeImageFormat.Jpeg && outputFormat == OfficeImageFormat.Jpeg) {
            bool canCopyExif = !source.ExifContainsResolution ||
                               (requested & OfficeImageMetadataKinds.Resolution) != 0;
            byte[]? sourceExif = source.Exif;
            if ((requested & OfficeImageMetadataKinds.Exif) != 0 &&
                !source.HasDuplicateJpegExif && IsValidJpegExif(sourceExif) && canCopyExif) {
                if (OfficeImageOrientationNormalizer.TryNeutralizeExifOrientation(sourceExif!, out exif)) {
                    preserved |= OfficeImageMetadataKinds.Exif;
                }
            }
            if ((requested & OfficeImageMetadataKinds.Xmp) != 0 && source.Xmp != null &&
                !source.HasExtendedJpegXmp && !source.HasDuplicateStandardJpegXmp &&
                IsValidJpegXmp(source.Xmp)) {
                xmp = source.Xmp;
                preserved |= OfficeImageMetadataKinds.Xmp;
            }
            if ((requested & OfficeImageMetadataKinds.Icc) != 0 && IsRgbIccProfile(source.Icc)) {
                icc = source.Icc;
                preserved |= OfficeImageMetadataKinds.Icc;
            }
        }
        if (orientationApplied && (requested & OfficeImageMetadataKinds.Orientation) != 0) {
            preserved |= OfficeImageMetadataKinds.Orientation;
            normalized |= OfficeImageMetadataKinds.Orientation;
        }
        jpeg = OfficeJpegMetadata.FromOwned(exif, xmp, icc);
    }

    private static bool IsRgbIccProfile(byte[]? profile) =>
        profile is { Length: >= 20 } &&
        OfficeIccProfileValidator.TryValidate(profile, 0, profile.Length) &&
        profile[16] == (byte)'R' &&
        profile[17] == (byte)'G' &&
        profile[18] == (byte)'B' &&
        profile[19] == (byte)' ';

    private static bool IsValidJpegExif(byte[]? exif) =>
        exif != null && HasPrefix(exif, JpegExifPrefix) &&
        OfficeTiffStructureValidator.TryValidateExif(
            exif, JpegExifPrefix.Length, exif.Length - JpegExifPrefix.Length);

    private static bool IsValidJpegXmp(byte[] xmp) =>
        HasPrefix(xmp, JpegXmpPrefix) &&
        OfficeXmpPacketValidator.TryValidate(
            xmp, JpegXmpPrefix.Length, xmp.Length - JpegXmpPrefix.Length);

    private static bool HasPrefix(byte[] data, byte[] prefix) {
        if (data.Length < prefix.Length) return false;
        for (int index = 0; index < prefix.Length; index++) {
            if (data[index] != prefix[index]) return false;
        }
        return true;
    }

    private static OfficeImageMetadataReport MetadataReport(
        OfficeImageOptimizationRequest request,
        OfficeImageMetadataKinds source,
        OfficeImageMetadataKinds requested,
        OfficeImageMetadataKinds preserved,
        OfficeImageMetadataKinds normalized,
        bool policyApplied = true,
        IEnumerable<OfficeDiagnostic>? notes = null) =>
        new OfficeImageMetadataReport(request.MetadataPolicy, source, requested, preserved & requested,
            normalized, policyApplied, notes);

    private static OfficeImageMetadataReport EmptyMetadata(OfficeImageMetadataPolicy policy) =>
        new OfficeImageMetadataReport(policy, OfficeImageMetadataKinds.None, OfficeImageMetadataKinds.None,
            OfficeImageMetadataKinds.None, OfficeImageMetadataKinds.None, policyApplied: false);
}
