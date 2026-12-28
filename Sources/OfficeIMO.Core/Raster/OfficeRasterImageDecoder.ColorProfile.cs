namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterImageDecoder {
    /// <summary>Converts the pixels of a PNG, JPEG, WebP, TIFF or JPEG XR picture from its embedded ICC profile to sRGB. Other formats only report the profile.</summary>
    /// <returns>Null, or the reason to report when the picture has a profile that cannot be applied.</returns>
    internal static string? ApplyEmbeddedColorProfile(byte[] bytes, OfficeImageFormat format, OfficeRasterDecodeOptions options, ref OfficeRasterImage image) {
        if (options.KeepSourceColors) return null;
        if (format is OfficeImageFormat.Gif or OfficeImageFormat.Bmp or OfficeImageFormat.Jpeg2000)
            return (OfficeImageMetadataInspector.Inspect(bytes, format, options.RetainedManagedBytes + image.PixelBuffer.LongLength, options.CancellationToken).Kinds &
                OfficeImageMetadataKinds.Icc) != 0 ? OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage : null;
        if (format is not (OfficeImageFormat.Png or OfficeImageFormat.Jpeg or OfficeImageFormat.Webp or
            OfficeImageFormat.Tiff or OfficeImageFormat.JpegXr)) return null;
        byte[]? profile = OfficeImageMetadataInspector.ReadIccProfile(bytes, format, OfficeIccPixelConverter.MaximumProfileBytes,
            options.CancellationToken, out bool hasProfile, options.FrameIndex);
        if (!hasProfile) return null;
        long retained = options.RetainedManagedBytes + bytes.LongLength;
        if (profile is { Length: > 20 } && profile[16] == 'C' && profile[17] == 'M' && profile[18] == 'Y' && profile[19] == 'K') {
            // The decoded pixels are already an approximation of the inks, so the picture is decoded again through its profile.
            if (!OfficeIccColorProfile.TryCreate(profile, out OfficeIccColorProfile? inks) || inks == null ||
                !OfficeIccRasterConverter.TryDecodeToSrgb(bytes, inks, options.WithAdditionalRetainedManagedBytes(image.PixelBuffer.LongLength), out OfficeRasterImage? converted) ||
                converted == null || converted.Width != image.Width || converted.Height != image.Height) return OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage;
            image = converted;
            if (options.DeepSamples != null) options.DeepSamples.Rgba = null;
            return null;
        }
        return OfficeIccPixelConverter.Apply(image, options.DeepSamples, profile, retained, options.CancellationToken);
    }
}
