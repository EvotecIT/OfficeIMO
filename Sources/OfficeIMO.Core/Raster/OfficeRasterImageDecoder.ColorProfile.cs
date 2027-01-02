namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterImageDecoder {
    /// <summary>True for a PNG with 16-bit samples and a profile or gamma, or a TIFF page of any depth that has an ICC profile.</summary>
    private static bool HasDeepColorProfile(byte[]? bytes, OfficeRasterDecodeOptions options) {
        const int pngFirstChunk = 8, pngBitDepth = 24, iccProfile = 34675;
        if (bytes == null || bytes.Length <= pngBitDepth) return false;
        if (bytes[0] == (byte)'I' && bytes[1] == (byte)'I' || bytes[0] == (byte)'M' && bytes[1] == (byte)'M')
            return OfficeTiffCodec.TryFindTag(bytes, iccProfile, options.FrameIndex, options.CancellationToken, out _, out _, out _);
        if (bytes[0] != 137 || bytes[1] != (byte)'P' || bytes[pngBitDepth] != 16) return false;
        // The profile comes before the image data. A chunk has a length, a name, its data and a checksum.
        for (long offset = pngFirstChunk; offset + 8 <= bytes.LongLength;) {
            ReadOnlySpan<byte> header = bytes.AsSpan((int)offset, 8);
            if (header.Slice(4).SequenceEqual("iCCP"u8) || header.Slice(4).SequenceEqual("gAMA"u8)) return true;
            if (header.Slice(4).SequenceEqual("IDAT"u8)) return false;
            offset += 12L + ((uint)header[0] << 24 | (uint)header[1] << 16 | (uint)header[2] << 8 | header[3]);
        }
        return false;
    }

    /// <summary>Converts the pixels of a picture from its embedded ICC profile, or from the gamma and chromaticities of a PNG, to sRGB.</summary>
    /// <remarks>With <see cref="OfficeRasterDecodeOptions.KeepSourceColors"/>, only the profile of CMYK inks is applied: the decoded pixels are RGB, so nobody could apply it later.</remarks>
    /// <returns>Null, or the reason to report when the picture has a profile that cannot be applied.</returns>
    internal static string? ApplyEmbeddedColorProfile(byte[] bytes, OfficeImageFormat format, OfficeRasterDecodeOptions options, ref OfficeRasterImage image) {
        if (options.KeepSourceColors && format is not (OfficeImageFormat.Jpeg or OfficeImageFormat.Tiff or OfficeImageFormat.JpegXr or OfficeImageFormat.Jpeg2000)) return null;
        if (format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Webp or
            OfficeImageFormat.Tiff or OfficeImageFormat.JpegXr or OfficeImageFormat.Jpeg2000 or OfficeImageFormat.Gif or OfficeImageFormat.Bmp)) return null;
        long retained = options.RetainedManagedBytes + bytes.LongLength;
        long live = retained + image.PixelBuffer.LongLength + (options.DeepSamples?.Rgba?.LongLength ?? 0L) * sizeof(ushort);
        byte[]? profile = OfficeImageMetadataInspector.ReadColorProfile(bytes, format, OfficeIccPixelConverter.GetMaximumProfileBytes(live),
            options.CancellationToken, out bool hasProfile, options.FrameIndex);
        if (!hasProfile) return null;
        bool inks = OfficeIccPixelConverter.HasColorSpace(profile, "CMYK");
        if (options.KeepSourceColors && !inks) return null;
        if (!inks && format != OfficeImageFormat.JpegXr) {
            int components = CountComponents(bytes, format, options);
            // A gray picture with an sRGB profile, which many programs write, already has the right colors.
            if (components == 1 && OfficeIccPixelConverter.HasColorSpace(profile, "RGB ") &&
                live + OfficeIccPixelConverter.GetWorkingBytes(profile) <= OfficeRasterGuards.MaxDecodedBytes && OfficeIccPixelConverter.Create(profile) is { IsSrgb: true }) return null;
            return components == 4 || components == 1 && OfficeIccPixelConverter.HasColorSpace(profile, "RGB ") ? OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage
                : OfficeIccPixelConverter.Apply(image, options.DeepSamples, profile, retained, options.CancellationToken);
        }
        // The decoded pixels are already an approximation of the inks, or of JPEG XR samples beyond the range of a byte,
        // so the picture is decoded again through its profile.
        if (live + OfficeIccPixelConverter.GetWorkingBytes(profile) > OfficeRasterGuards.MaxDecodedBytes ||
            profile == null || !OfficeIccColorProfile.TryCreate(profile, out OfficeIccColorProfile? source) || source == null) return OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage;
        if (!inks) {
            OfficeJpegXrDecoder.Container container = OfficeJpegXrDecoder.ReadContainer(bytes, options.CancellationToken);
            // Only a multichannel picture can use a profile of another model, such as 3CLR.
            if (!container.Multichannel && !OfficeIccPixelConverter.HasColorSpace(profile, container.Gray ? "GRAY" : "RGB ")) return OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage;
            if (container.BitDepth < 3 && container.ColorComponents == source.ComponentCount && OfficeIccPixelConverter.Create(profile) is { IsSrgb: true }) return null;
        }
        if (!OfficeIccRasterConverter.TryDecodeToSrgb(bytes, source, options.WithAdditionalRetainedManagedBytes(live - retained), out OfficeRasterImage? converted) ||
            converted == null || converted.Width != image.Width || converted.Height != image.Height) return OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage;
        image = converted;
        if (options.DeepSamples != null) options.DeepSamples.Rgba = null;
        return null;
    }

    /// <summary>
    /// Prepares the conversion of a PNG or JPEG whose rows are converted while they are decoded. Null when nothing has to be
    /// converted, or when <see cref="ApplyEmbeddedColorProfile(byte[], OfficeImageFormat, OfficeRasterDecodeOptions, ref OfficeRasterImage)"/>
    /// reports the profile instead.
    /// </summary>
    internal static OfficeIccPixelConverter? TryCreateRowConverter(byte[] bytes, OfficeImageFormat format, long imageBytes,
        OfficeRasterDecodeOptions options, out long workingBytes) {
        byte[]? profile = OfficeImageMetadataInspector.ReadColorProfile(bytes, format,
            OfficeIccPixelConverter.GetMaximumProfileBytes(bytes.LongLength + imageBytes), options.CancellationToken, out _);
        workingBytes = OfficeIccPixelConverter.GetWorkingBytes(profile);
        if (profile == null) return null;
        int components = CountComponents(bytes, format, options);
        if (components == 4) return OfficeIccPixelConverter.CreateForInks(profile);
        OfficeIccPixelConverter? converter = OfficeIccPixelConverter.Create(profile);
        return converter is { IsSrgb: false } && converter.IsGray == (components == 1) ? converter : null;
    }

    /// <summary>Converts all frames of an animated WebP or GIF, which share one profile.</summary>
    private static string? ApplyEmbeddedColorProfile(byte[] bytes, OfficeImageFormat format, OfficeRasterDecodeOptions options, OfficeRasterImage[] frames) {
        if (format is not (OfficeImageFormat.Webp or OfficeImageFormat.Gif)) return ApplyEmbeddedColorProfile(bytes, format, options, ref frames[0]);
        if (options.KeepSourceColors) return null;
        long live = options.RetainedManagedBytes + bytes.LongLength;
        foreach (OfficeRasterImage frame in frames) live += frame.PixelBuffer.LongLength;
        byte[]? profile = OfficeImageMetadataInspector.ReadIccProfile(bytes, format, OfficeIccPixelConverter.GetMaximumProfileBytes(live), options.CancellationToken, out bool hasProfile);
        return hasProfile ? OfficeIccPixelConverter.Apply(frames, null, profile, options.RetainedManagedBytes + bytes.LongLength, options.CancellationToken) : null;
    }

    /// <summary>Color channels of the file: 1 for gray, 4 for the inks of a CMYK JPEG, JPEG XR or TIFF page, the number of channels of a multichannel JPEG XR, otherwise 3. JPEG 2000 also counts as 3 without a profile of its inks. The decoded pixels no longer tell.</summary>
    internal static int CountComponents(byte[] bytes, OfficeImageFormat format, OfficeRasterDecodeOptions options) {
        const int pngColorType = 25, photometricInterpretation = 262;
        if (format == OfficeImageFormat.Png) return bytes.Length > pngColorType && (bytes[pngColorType] & 2) == 0 ? 1 : 3;
        if (format == OfficeImageFormat.Jpeg)
            return OfficeImageReader.TryIdentifyByContent(bytes, null, options.CancellationToken, out OfficeImageInfo info) ? info.JpegComponentCount ?? 3 : 3;
        if (format == OfficeImageFormat.JpegXr) return OfficeJpegXrDecoder.ReadContainer(bytes, options.CancellationToken).ColorComponents;
        if (format != OfficeImageFormat.Tiff ||
            !OfficeTiffCodec.TryFindTag(bytes, photometricInterpretation, options.FrameIndex, options.CancellationToken, out int type, out int count, out int offset) ||
            type is not (3 or 4 or 16) || count != 1) return 3;
        // The decoder takes the value in 16, 32 or 64 bits. Known ones fit the lowest 16, which come last in big-endian files.
        if (bytes[0] != (byte)'I') offset += type == 3 ? 0 : type == 4 ? 2 : 6;
        return (bytes[0] == (byte)'I' ? bytes[offset] | bytes[offset + 1] << 8 : bytes[offset] << 8 | bytes[offset + 1]) switch { 0 or 1 => 1, 5 => 4, _ => 3 };
    }
}
