using OfficeIMO.Drawing;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    private const string SupportedImageMessage =
        "PdfDocument.Image accepts JPEG, supported SVG, and the raster formats decoded by OfficeIMO.Drawing. JPEG and writer-safe PNG payloads are embedded directly; other supported payloads are normalized to PNG once before PDF serialization.";
    private static readonly ConditionalWeakTable<byte[], PreparedImageCacheEntry> PreparedImageCache = new();

    // Prepared images by source content: the array-keyed cache above misses whenever the same image arrives in a
    // new array (an OfficeDrawingImage or page background copies its source; the next document decodes its logo
    // afresh), and preparing a PNG inflates, unfilters and splits its alpha - large-object-heap churn on every
    // render. A prepared image is immutable once built, so equal content can share one.
    private static readonly PreparedImageContentCache PreparedImagesByContent = new();

    private sealed class PreparedImageContentCache {
        private const int MaxEntries = 32;
        private const long MaxBytes = 32L * 1024L * 1024L;
        private readonly object _sync = new();
        private readonly System.Collections.Generic.Dictionary<string, PreparedImage> _entries = new(System.StringComparer.Ordinal);
        private long _bytes;

        private static string Key(byte[] sourceHash, bool keepDeepSamples) =>
            System.Convert.ToBase64String(sourceHash) + (keepDeepSamples ? "16" : "8");

        internal bool TryGet(byte[] sourceHash, bool keepDeepSamples, out PreparedImage prepared) {
            lock (_sync) {
                return _entries.TryGetValue(Key(sourceHash, keepDeepSamples), out prepared);
            }
        }

        internal void Add(byte[] sourceHash, bool keepDeepSamples, PreparedImage prepared) {
            long size = prepared.Data.LongLength + (prepared.PreparedStream?.Data.LongLength ?? 0L) +
                (prepared.PreparedStream?.SoftMask?.Data.LongLength ?? 0L) + (prepared.PreparedStream?.IccProfile?.LongLength ?? 0L) +
                (prepared.PreparedStream?.IndexedPalette?.LongLength ?? 0L);
            if (size > MaxBytes / 4) {
                return;
            }

            string key = Key(sourceHash, keepDeepSamples);
            lock (_sync) {
                if (_entries.ContainsKey(key)) {
                    return;
                }

                // Clear-all eviction keeps this simple; an LRU would suit a process that cycles through more
                // distinct images than the cache holds.
                if (_entries.Count >= MaxEntries || _bytes + size > MaxBytes) {
                    _entries.Clear();
                    _bytes = 0;
                }

                _entries[key] = prepared;
                _bytes += size;
            }
        }
    }

    private sealed class PreparedImageCacheEntry {
        internal object Gate { get; } = new();
        internal byte[]? SourceHash { get; set; }
        internal PreparedImage Prepared { get; set; }
        internal bool HasPrepared { get; set; }
        internal bool KeepsDeepSamples { get; set; }
        internal bool DataIsSourceCopy { get; set; }
    }

    internal readonly struct PreparedImage {
        internal PreparedImage(
            byte[] data,
            OfficeImageInfo info,
            OfficeImageFormat sourceFormat,
            bool wasTranscoded,
            PdfWriter.PdfImageStream? preparedStream = null,
            OfficeDrawing? svgDrawing = null) {
            Data = data;
            Info = info;
            SourceFormat = sourceFormat;
            WasTranscoded = wasTranscoded;
            PreparedStream = preparedStream;
            SvgDrawing = svgDrawing;
        }

        internal byte[] Data { get; }
        internal OfficeImageInfo Info { get; }
        internal OfficeImageFormat SourceFormat { get; }
        internal bool WasTranscoded { get; }
        internal PdfWriter.PdfImageStream? PreparedStream { get; }
        /// <summary>The parsed drawing of an SVG image kept as vectors; <c>null</c> for raster images.</summary>
        internal OfficeDrawing? SvgDrawing { get; }
    }

    /// <summary>
    /// Checks whether image bytes can be embedded by the first-party PDF writer.
    /// </summary>
    public static bool TryValidateImageBytes(byte[] data, out OfficeImageInfo? imageInfo, out string? unsupportedReason) {
        // Image placement draws Windows metafiles as vectors, so they are validated through the same conversion and
        // SVG admission; a metafile that cannot be converted still falls back to raster preparation there.
        if (OfficeMetafileSvgConverter.IsMetafile(data)) {
            return TryPrepareImageKeepingSvg(data, CancellationToken.None, out _, out imageInfo, out unsupportedReason);
        }

        bool prepared = TryPrepareImageBytes(data, out _, out imageInfo, out _, out unsupportedReason);
        return prepared;
    }

    /// <summary>
    /// Prepares source image bytes for first-party PDF embedding. Writer-safe JPEG and PNG data is retained;
    /// supported SVG and other raster formats supported by <see cref="OfficeRasterImageDecoder"/> are normalized to PNG.
    /// </summary>
    public static bool TryPrepareImageBytes(
        byte[] data,
        out byte[] preparedBytes,
        out OfficeImageInfo? imageInfo,
        out bool wasTranscoded,
        out string? unsupportedReason) =>
        TryPrepareImageBytes(data, CancellationToken.None, out preparedBytes, out imageInfo, out wasTranscoded, out unsupportedReason);

    internal static bool TryPrepareImageBytes(
        byte[] data,
        CancellationToken cancellationToken,
        out byte[] preparedBytes,
        out OfficeImageInfo? imageInfo,
        out bool wasTranscoded,
        out string? unsupportedReason) {
        preparedBytes = System.Array.Empty<byte>();
        imageInfo = null;
        wasTranscoded = false;
        unsupportedReason = null;
        try {
            PreparedImage prepared = PrepareImageBytes(data, cancellationToken);
            preparedBytes = CloneWithCancellation(prepared.Data, cancellationToken);
            imageInfo = prepared.Info;
            wasTranscoded = prepared.WasTranscoded;
            return true;
        } catch (NotSupportedException ex) {
            unsupportedReason = ex.Message;
            return false;
        } catch (ArgumentException ex) {
            unsupportedReason = ex.Message;
            return false;
        } catch (OfficeLimitExceededException ex) when (ex.Owner == OfficeLimitOwners.ImageExport) {
            unsupportedReason = ex.Message;
            return false;
        }
    }

    internal static OfficeImageInfo ValidateImageBytes(byte[] data) => PrepareImageBytes(data).Info;

    /// <summary>
    /// Prepares image bytes for a placement that draws SVG as vectors. SVG is validated by parsing it once
    /// and is kept as SVG with its parsed drawing; every other format is prepared as by <see cref="PrepareImageBytes(byte[], bool, CancellationToken)"/>.
    /// </summary>
    internal static PreparedImage PrepareImageKeepingSvg(byte[] data, bool keepDeepSamples = true, CancellationToken cancellationToken = default) {
        Guard.NotNullOrEmpty(data, nameof(data));
        cancellationToken.ThrowIfCancellationRequested();
        // Windows metafiles are drawn as vectors through their SVG form.
        if (OfficeMetafileSvgConverter.TryConvert(data, out byte[] metafileSvg, cancellationToken)) {
            try {
                return PrepareSvgImage(metafileSvg, new OfficeImageInfo(OfficeImageFormat.Svg, 0, 0), cancellationToken);
            } catch (NotSupportedException) {
                // A picture beyond the vector limits is still drawn, as pixels.
                return PrepareImageBytes(data, keepDeepSamples, cancellationToken);
            }
        }
        return IsSvgImage(data, out OfficeImageInfo svgInfo)
            ? PrepareSvgImage(data, svgInfo, cancellationToken)
            : PrepareImageBytes(data, keepDeepSamples, cancellationToken);
    }

    private static PreparedImage PrepareSvgImage(byte[] data, OfficeImageInfo svgInfo, CancellationToken cancellationToken) {
        // A caller that passes back a snapshot returned here (validation, then admission) reuses its parse.
        OfficeDrawing drawing = PdfSvgImageReader.Read(data, cancellationToken: cancellationToken);
        byte[] snapshot = CloneWithCancellation(data, cancellationToken);
        PdfSvgImageReader.Remember(snapshot, drawing);
        if (svgInfo.Width <= 0 || svgInfo.Height <= 0) {
            svgInfo = new OfficeImageInfo(OfficeImageFormat.Svg,
                Math.Max(1, (int)Math.Ceiling(drawing.Width)), Math.Max(1, (int)Math.Ceiling(drawing.Height)));
        }
        return new PreparedImage(snapshot, svgInfo, OfficeImageFormat.Svg, wasTranscoded: false, svgDrawing: drawing);
    }

    /// <summary>
    /// Prepares image bytes for a placement that draws SVG as vectors, returning <c>false</c> with the reason
    /// for content the PDF writer cannot place. SVG bytes come back unchanged rather than rasterized.
    /// </summary>
    internal static bool TryPrepareImageKeepingSvg(
        byte[] data,
        CancellationToken cancellationToken,
        out byte[] preparedBytes,
        out OfficeImageInfo? imageInfo,
        out string? unsupportedReason) {
        preparedBytes = System.Array.Empty<byte>();
        imageInfo = null;
        unsupportedReason = null;
        try {
            PreparedImage prepared = PrepareImageKeepingSvg(data, cancellationToken: cancellationToken);
            // SVG snapshots are owned by the caller already; raster results are shared with the prepared-image cache.
            preparedBytes = prepared.SvgDrawing != null ? prepared.Data : CloneWithCancellation(prepared.Data, cancellationToken);
            imageInfo = prepared.Info;
            return true;
        } catch (NotSupportedException ex) {
            if (TryPrepareImageWithoutColorProfile(data, cancellationToken, out PreparedImage converted)) {
                preparedBytes = CloneWithCancellation(converted.Data, cancellationToken);
                imageInfo = converted.Info;
                return true;
            }
            unsupportedReason = ex.Message;
            return false;
        } catch (ArgumentException ex) {
            unsupportedReason = ex.Message;
            return false;
        } catch (OfficeLimitExceededException ex) when (ex.Owner == OfficeLimitOwners.ImageExport) {
            unsupportedReason = ex.Message;
            return false;
        }
    }

    /// <summary>
    /// Prepares a picture whose embedded color profile the PDF writer can neither keep nor apply itself. A document shows such a
    /// picture all the same: four ink JPEG is converted to sRGB through its profile, and other pictures keep their stored colors.
    /// </summary>
    private static bool TryPrepareImageWithoutColorProfile(byte[] data, CancellationToken cancellationToken, out PreparedImage prepared) {
        prepared = default;
        try {
            if (!OfficeImageReader.TryIdentifyByContent(data, null, cancellationToken, out OfficeImageInfo info) ||
                info.Format is not (OfficeImageFormat.Jpeg or OfficeImageFormat.Tiff or OfficeImageFormat.Gif or OfficeImageFormat.Webp or OfficeImageFormat.Bmp) ||
                !OfficeImagePdfCompatibility.TryValidateTranscodeDimensions(info, OfficeImagePdfCompatibility.DefaultMaxTranscodePixels, out _)) return false;
            OfficeImageMetadataSnapshot metadata = OfficeImageMetadataInspector.Inspect(data, info.Format, retainedManagedBytes: 0L, cancellationToken: cancellationToken);
            if ((metadata.Kinds & OfficeImageMetadataKinds.Icc) == 0) return false;

            if (info.Format == OfficeImageFormat.Jpeg && metadata.Icc != null &&
                PdfWriter.TryGetJpegComponentCount(data, cancellationToken, out int components) && components == 4 &&
                OfficeIccColorProfile.TryCreate(metadata.Icc, out OfficeIccColorProfile? profile) && profile != null &&
                OfficeIccRasterConverter.TryDecodeToSrgb(data, profile, new OfficeRasterDecodeOptions { CancellationToken = cancellationToken },
                    out OfficeRasterImage? raster) && raster != null) {
                prepared = PrepareImageBytes(OfficeJpegWriter.WriteRgba(raster.Width, raster.Height, raster.PixelBuffer, raster.RowLength, ConvertedPhotoQuality), cancellationToken);
                return true;
            }

            OfficeImageMetadataRemovalResult plain = OfficeImageMetadata.Remove(data, OfficeImageMetadataProfileKinds.Icc, cancellationToken);
            if ((plain.RemovedProfiles & OfficeImageMetadataProfileKinds.Icc) == 0) return false;
            prepared = PrepareImageBytes(plain.EncodedBytes, cancellationToken);
            return true;
        } catch (Exception exception) when (exception is NotSupportedException or FormatException or ArgumentException or InvalidDataException or OfficeLimitExceededException) {
            return false;
        }
    }

    /// <summary>The JPEG quality for a photo whose colors had to be converted.</summary>
    private const int ConvertedPhotoQuality = 90;

    /// <summary>Identifies SVG by content without parsing or rendering it.</summary>
    internal static bool IsSvgImage(byte[] data, out OfficeImageInfo info) {
        if (OfficeImageReader.TryIdentifyByContent(data, null, out info) && info.Format == OfficeImageFormat.Svg) return true;
        info = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        return false;
    }


    internal static PreparedImage PrepareImageBytes(byte[] data, CancellationToken cancellationToken = default) =>
        PrepareImageBytes(data, keepDeepSamples: true, cancellationToken);

    /// <summary>Prepares an image for writing, once per content.</summary>
    /// <param name="data">Encoded image bytes.</param>
    /// <param name="keepDeepSamples">False when the PDF version is known to allow only eight bits, which saves converting them twice.</param>
    /// <param name="cancellationToken">Cancels the preparation.</param>
    internal static PreparedImage PrepareImageBytes(byte[] data, bool keepDeepSamples, CancellationToken cancellationToken) {
        Guard.NotNullOrEmpty(data, nameof(data));
        cancellationToken.ThrowIfCancellationRequested();
        // PNG and JPEG are stored as they are, so both requests share one result.
        keepDeepSamples |= LooksLikePng(data) || LooksLikeJpeg(data);
        // A system/caller codec can change during the process lifetime. Do not reuse HEIC
        // pixels from a different codec registration or bypass a later availability failure.
        if (cancellationToken.CanBeCanceled ||
            OfficeImageReader.HasHeicSignature(data, cancellationToken) && !OfficeImageReader.HasAvifSignature(data, cancellationToken)) {
            return PrepareImageBytesCore(data, keepDeepSamples, cancellationToken);
        }

        PreparedImageCacheEntry entry = PreparedImageCache.GetValue(data, static _ => new PreparedImageCacheEntry());
        lock (entry.Gate) {
            // Most prepared images keep a byte-for-byte copy of their source, and comparing against it is far
            // cheaper than hashing the source again to prove the caller has not changed the array since.
            if (entry.HasPrepared && entry.KeepsDeepSamples == keepDeepSamples && entry.DataIsSourceCopy && BytesEqual(data, entry.Prepared.Data)) {
                return entry.Prepared;
            }
        }

        byte[] sourceHash = ComputeImageSourceHash(data);

        lock (entry.Gate) {
            if (entry.HasPrepared && entry.KeepsDeepSamples == keepDeepSamples &&
                entry.SourceHash != null &&
                System.Linq.Enumerable.SequenceEqual(entry.SourceHash, sourceHash)) {
                return entry.Prepared;
            }

            if (!PreparedImagesByContent.TryGet(sourceHash, keepDeepSamples, out PreparedImage prepared)) {
                prepared = PrepareImageBytesCore(data, keepDeepSamples, cancellationToken);
                // SVG can contain raster resources decoded by the current external codec.
                // Re-evaluate those resources rather than retaining codec-dependent pixels.
                if (prepared.SourceFormat == OfficeImageFormat.Svg) return prepared;
                PreparedImagesByContent.Add(sourceHash, keepDeepSamples, prepared);
            }
            entry.SourceHash = sourceHash;
            entry.Prepared = prepared;
            entry.DataIsSourceCopy = BytesEqual(data, prepared.Data);
            entry.HasPrepared = true;
            entry.KeepsDeepSamples = keepDeepSamples;
            return prepared;
        }
    }

    private static PreparedImage PrepareImageBytesCore(byte[] data, bool keepDeepSamples, CancellationToken cancellationToken) {
        if (!OfficeImageReader.TryIdentify(data, null, cancellationToken, out OfficeImageInfo sourceInfo)) {
            // Keep the established pass-through contract for JPEG streams whose dimensions are not
            // understood by the managed header reader. The PDF writer embeds JPEG data without
            // decoding it, and layout deliberately falls back to the requested/page box in this case.
            if (LooksLikeJpeg(data)) {
                OfficeImageMetadataSnapshot jpegMetadata = OfficeImageMetadataInspector.Inspect(
                    data,
                    OfficeImageFormat.Jpeg,
                    retainedManagedBytes: 0L,
                    cancellationToken: cancellationToken);
                bool hasJpegIcc = (jpegMetadata.Kinds & OfficeImageMetadataKinds.Icc) != 0;
                if (hasJpegIcc && jpegMetadata.Icc == null) {
                    throw new NotSupportedException(
                        SupportedImageMessage + " The embedded JPEG ICC profile cannot be retained or normalized safely.");
                }
                if (hasJpegIcc) {
                    if (!PdfWriter.TryGetJpegComponentCount(data, cancellationToken, out int jpegComponentCount)) {
                        throw new NotSupportedException(
                            SupportedImageMessage + " The tagged JPEG component count cannot be verified; four-component JPEG data cannot be normalized safely.");
                    }
                    if (jpegComponentCount == 4) {
                        throw new NotSupportedException(
                            SupportedImageMessage + " A four-component JPEG with an embedded ICC profile cannot be normalized safely.");
                    }
                }
                return new PreparedImage(
                    CloneWithCancellation(data, cancellationToken),
                    new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0),
                    OfficeImageFormat.Jpeg,
                    wasTranscoded: false);
            }

            // Metadata identification deliberately rejects PNG dimensions that exceed the
            // shared raster budget. Preserve the PDF writer's more specific validation
            // diagnostic instead of collapsing those payloads into an unknown header.
            if (LooksLikePng(data)) {
                if (PdfWriter.TryGetPngImageData(data, cancellationToken, out PdfWriter.PdfImageStream pngImage, out string? pngReason)) {
                    return PrepareImageWithOrientation(CloneWithCancellation(data, cancellationToken),
                        new OfficeImageInfo(OfficeImageFormat.Png, pngImage.PixelWidth, pngImage.PixelHeight), pngImage,
                        OfficeImageMetadataInspector.Inspect(data, OfficeImageFormat.Png, 0L, cancellationToken).Orientation);
                }

                string suffix = string.IsNullOrWhiteSpace(pngReason) ? string.Empty : " " + pngReason;
                throw new NotSupportedException(SupportedImageMessage + suffix);
            }

            throw new NotSupportedException(SupportedImageMessage + " The source image header is not recognized.");
        }

        if (sourceInfo.Format == OfficeImageFormat.Heic) {
            // HEIF composition owns orientation and source color together. Normalize once before
            // the PDF metadata path, which otherwise handles orientation on retained JPEG/PNG samples.
            byte[] png = OfficeImageReader.NormalizeForEmbedding(data, null, out _, out OfficeRasterDecodeInfo? heicInfo, cancellationToken);
            PreparedImage prepared = PrepareImageBytesCore(png, keepDeepSamples, cancellationToken);
            if (prepared.PreparedStream != null && heicInfo != null) {
                prepared.PreparedStream.HdrToneMapped = heicInfo.HdrToneMapped;
                prepared.PreparedStream.DeepSourceBits = heicInfo.DeepSourceBits;
            }
            return new PreparedImage(prepared.Data, prepared.Info, OfficeImageFormat.Heic,
                wasTranscoded: true, prepared.PreparedStream);
        }

        OfficeImageMetadataSnapshot sourceMetadata = OfficeImageMetadataInspector.Inspect(
            data,
            sourceInfo.Format,
            retainedManagedBytes: 0L,
            cancellationToken: cancellationToken);
        bool hasEmbeddedIccProfile = (sourceMetadata.Kinds & OfficeImageMetadataKinds.Icc) != 0;
        if (hasEmbeddedIccProfile && sourceMetadata.Icc == null && sourceInfo.Format != OfficeImageFormat.Png) {
            throw new NotSupportedException(
                SupportedImageMessage + " The embedded ICC profile cannot be retained or normalized safely.");
        }

        if (sourceInfo.Format == OfficeImageFormat.Jpeg) {
            bool hasComponentCount = PdfWriter.TryGetJpegFrameMetadata(data, cancellationToken,
                out int componentCount, out int samplePrecision, out byte frameMarker);
            bool requiresNormalization = hasComponentCount &&
                (samplePrecision != 8 || frameMarker is not (0xC0 or 0xC1 or 0xC2));
            if (hasEmbeddedIccProfile && !hasComponentCount) {
                throw new NotSupportedException(
                    SupportedImageMessage + " The tagged JPEG component count cannot be verified; four-component JPEG data cannot be normalized safely.");
            }
            if (requiresNormalization || (hasComponentCount && componentCount == 4)) {
                if (hasEmbeddedIccProfile) {
                    throw new NotSupportedException(
                        SupportedImageMessage + (componentCount == 4
                            ? " A four-component JPEG with an embedded ICC profile cannot be normalized safely."
                            : " An arithmetic, lossless or high-precision JPEG with an embedded ICC profile cannot be normalized safely."));
                }
                if (!OfficeImagePdfCompatibility.TryValidateTranscodeDimensions(
                        sourceInfo,
                        OfficeImagePdfCompatibility.DefaultMaxTranscodePixels,
                        out string? jpegTranscodeLimitReason)) {
                    throw new NotSupportedException(SupportedImageMessage + " " + jpegTranscodeLimitReason);
                }
                if (!OfficeImagePngConverter.TryConvertToPng(data,
                        new OfficeRasterDecodeOptions { ApplyExifOrientation = false },
                        out byte[] normalizedJpegPng, out _, cancellationToken) ||
                    !OfficeImageReader.TryIdentify(normalizedJpegPng, null, cancellationToken, out OfficeImageInfo normalizedJpegInfo)) {
                    throw new NotSupportedException(SupportedImageMessage + " JPEG data could not be normalized safely for PDF embedding.");
                }
                if (!PdfWriter.TryGetPngImageData(
                        normalizedJpegPng,
                        cancellationToken,
                        out PdfWriter.PdfImageStream normalizedJpegStream,
                        out string? normalizedJpegReason)) {
                    string suffix = string.IsNullOrWhiteSpace(normalizedJpegReason) ? string.Empty : " " + normalizedJpegReason;
                    throw new NotSupportedException(SupportedImageMessage + " JPEG data could not be normalized safely for PDF embedding." + suffix);
                }
                if (samplePrecision > 8) normalizedJpegStream.DeepSourceBits = samplePrecision;
                return PrepareImageWithOrientation(normalizedJpegPng, normalizedJpegInfo, normalizedJpegStream,
                    sourceMetadata.Orientation, wasTranscoded: true, sourceInfo.Format);
            }
            if (componentCount != 0 && componentCount != 1 && componentCount != 3) {
                throw new NotSupportedException(SupportedImageMessage + " JPEG component count is not supported for PDF embedding.");
            }
            byte[] jpegSnapshot = CloneWithCancellation(data, cancellationToken);
            return PrepareImageWithOrientation(jpegSnapshot, sourceInfo,
                PdfWriter.CreatePreparedJpegStream(jpegSnapshot, sourceInfo, hasComponentCount ? componentCount : 0, cancellationToken),
                sourceMetadata.Orientation);
        }

        if (sourceInfo.Format == OfficeImageFormat.Png) {
            if (PdfWriter.TryGetPngImageData(data, cancellationToken, out PdfWriter.PdfImageStream sourcePngImage, out string? sourcePngReason)) {
                return PrepareImageWithOrientation(CloneWithCancellation(data, cancellationToken), sourceInfo,
                    sourcePngImage, sourceMetadata.Orientation);
            }

            string suffix = string.IsNullOrWhiteSpace(sourcePngReason) ? string.Empty : " " + sourcePngReason;
            throw new NotSupportedException(SupportedImageMessage + suffix);
        }

        if (hasEmbeddedIccProfile) {
            throw new NotSupportedException(
                SupportedImageMessage + $" The embedded {sourceInfo.Format} ICC profile cannot be retained through PNG normalization.");
        }

        if (!OfficeImagePdfCompatibility.TryValidateTranscodeDimensions(
                sourceInfo,
                OfficeImagePdfCompatibility.DefaultMaxTranscodePixels,
                out string? transcodeLimitReason)) {
            throw new NotSupportedException(SupportedImageMessage + " " + transcodeLimitReason);
        }

        byte[] normalizedPng;
        OfficeRasterDecodeInfo? decodeInfo = null;
        if (sourceInfo.Format == OfficeImageFormat.Svg) {
            OfficeDrawing vector = PdfSvgImageReader.Read(data, cancellationToken: cancellationToken);
            normalizedPng = OfficeDrawingRasterRenderer.ToPng(vector, new OfficeDrawingRasterRenderOptions {
                Background = OfficeColor.Transparent,
                MaxRasterPixels = OfficeImagePdfCompatibility.DefaultMaxTranscodePixels,
                ThrowOnImageDecodeFailure = true,
                LimitRasterPaintWork = true,
                CancellationToken = cancellationToken
            });
        } else if (!OfficeImagePngConverter.TryConvertToPng(data,
                new OfficeRasterDecodeOptions {
                    ApplyExifOrientation = false, KeepDeepSamples = keepDeepSamples,
                    MaxDecodedPixels = sourceInfo.Format is OfficeImageFormat.Emf or OfficeImageFormat.Wmf
                        ? OfficeImagePdfCompatibility.DefaultMaxTranscodePixels : OfficeRasterGuards.MaxPixels
                },
                out normalizedPng, out decodeInfo, cancellationToken)) {
            throw new NotSupportedException(
                $"{SupportedImageMessage} Detected {sourceInfo.Format} ({sourceInfo.ContentType}), but it could not be normalized.");
        }

        if (!PdfWriter.TryGetPngImageData(normalizedPng, cancellationToken, out PdfWriter.PdfImageStream normalizedImage, out string? normalizedReason)) {
            string suffix = string.IsNullOrWhiteSpace(normalizedReason) ? string.Empty : " " + normalizedReason;
            throw new NotSupportedException(
                $"{SupportedImageMessage} Detected {sourceInfo.Format} ({sourceInfo.ContentType}), but it could not be normalized.{suffix}");
        }

        if (decodeInfo != null) {
            normalizedImage.HdrToneMapped = decodeInfo.HdrToneMapped;
            normalizedImage.OmittedContent = decodeInfo.OmittedContent;
            normalizedImage.DeepSourceBits = decodeInfo.DeepSourceBits;
        }
        OfficeImageInfo normalizedInfo = OfficeImageReader.TryIdentify(
            normalizedPng,
            null,
            cancellationToken,
            out OfficeImageInfo identifiedNormalized)
                ? identifiedNormalized
                : new OfficeImageInfo(
                    OfficeImageFormat.Png,
                    normalizedImage.PixelWidth,
                    normalizedImage.PixelHeight,
                    sourceInfo.DpiX,
                    sourceInfo.DpiY);
        return PrepareImageWithOrientation(normalizedPng, normalizedInfo, normalizedImage,
            sourceMetadata.Orientation, wasTranscoded: true, sourceInfo.Format);
    }

    private static bool BytesEqual(byte[] left, byte[] right) {
#if NET8_0_OR_GREATER
        return left.AsSpan().SequenceEqual(right);
#else
        if (left.Length != right.Length) return false;
        for (int i = 0; i < left.Length; i++) {
            if (left[i] != right[i]) return false;
        }
        return true;
#endif
    }

    private static byte[] ComputeImageSourceHash(byte[] data) {
#if NET6_0_OR_GREATER
        return SHA256.HashData(data);
#else
        using (SHA256 sha256 = SHA256.Create()) {
            return sha256.ComputeHash(data);
        }
#endif
    }

    private static byte[] CloneWithCancellation(byte[] source, CancellationToken cancellationToken) {
        var copy = new byte[source.Length];
        const int chunkSize = 64 * 1024;
        for (int offset = 0; offset < source.Length; offset += chunkSize) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chunkSize, source.Length - offset);
            Buffer.BlockCopy(source, offset, copy, offset, count);
        }
        return copy;
    }

    private static bool LooksLikeJpeg(byte[] data) =>
        data.Length >= 4 &&
        data[0] == 0xFF &&
        data[1] == 0xD8 &&
        data[data.Length - 2] == 0xFF &&
        data[data.Length - 1] == 0xD9;

    private static bool LooksLikePng(byte[] data) =>
        data.Length >= 8 &&
        data[0] == 137 && data[1] == 80 && data[2] == 78 && data[3] == 71 &&
        data[4] == 13 && data[5] == 10 && data[6] == 26 && data[7] == 10;
}
