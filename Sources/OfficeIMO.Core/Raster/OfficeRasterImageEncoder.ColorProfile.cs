namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterImageEncoder {
    /// <summary>
    /// Keeps the colors of a picture whose <see cref="OfficeRasterImage.Metadata"/> has a profile, when the caller names no metadata: an RGB profile is
    /// written with the pixels where the file can carry it, and everything else is converted to sRGB. sRGB and unusable profiles are left out.
    /// </summary>
    private static OfficeRasterImage FitColors(OfficeRasterImage image, OfficeImageExportFormat format, OfficeRasterEncodingOptions options, CancellationToken cancellationToken) {
        if (image.Metadata == null || IsBlackAndWhite(format, options) || options.Jpeg.Metadata.HasData) return image;
        // AVIF stores gray pictures without color planes. JPEG blends transparent pixels with the background, which is an sRGB color.
        bool keep = CarriesColorProfile(format) && image.HasRelatedRgbProfile &&
            !(format == OfficeImageExportFormat.Avif && OfficeIccPixelConverter.HasOnlyGrayPixels(image.PixelBuffer, cancellationToken)) &&
            !(format == OfficeImageExportFormat.Jpeg && OfficeRasterImage.DependsOnProfile(options.Jpeg.Background) && HasTransparency(image.PixelBuffer, cancellationToken));
        // Writing the profile needs no tables, so it also works for pictures that cannot be converted within the memory limit.
        OfficeIccPixelConverter? converter = keep && !image.CanReadProfile ? null : image.GetProfileConverter(cancellationToken);
        if (!keep) return converter == null ? image : image.ToSrgb(converter, cancellationToken);
        if (converter != null || !image.CanReadProfile && IsValid(image.Metadata.IccProfileData, cancellationToken)) options.ColorProfile = image.Metadata.IccProfileData;
        return image;
    }

    /// <summary>Does the same for frames, which share one profile. Frames with different profiles are converted to sRGB.</summary>
    private static OfficeRasterFrames FitColors(OfficeRasterFrames frames, OfficeImageExportFormat format, OfficeRasterEncodingOptions options, CancellationToken cancellationToken) {
        if (IsBlackAndWhite(format, options)) return frames;
        OfficeRasterImage first = frames[0].Image;
        bool shared = CarriesColorProfile(format) && first.HasRelatedRgbProfile;
        long bytes = 64L * 1024L;
        for (int index = 0; index < frames.Count; index++) {
            OfficeRasterImage image = frames[index].Image;
            bytes += image.PixelBuffer.LongLength;
            shared = shared && image.HasRelatedRgbProfile && first.Metadata!.IccProfileData.AsSpan().SequenceEqual(image.Metadata!.IccProfileData);
        }
        if (shared) {
            if (first.CanReadProfile ? first.GetProfileConverter(cancellationToken) != null : IsValid(first.Metadata!.IccProfileData, cancellationToken)) options.ColorProfile = first.Metadata!.IccProfileData;
            return frames;
        }
        // One converter at a time stays in memory. Frames of an animation have the same profile and use it together.
        OfficeIccPixelConverter? converter = null;
        byte[]? profile = null;
        OfficeRasterFrame[]? converted = null;
        for (int index = 0; index < frames.Count; index++) {
            OfficeRasterFrame frame = frames[index];
            OfficeRasterImage image = frame.Image;
            if (converter != null && image.HasRelatedProfile && profile.AsSpan().SequenceEqual(image.Metadata!.IccProfileData)) {
                if (!image.IsDescribedBy(converter, cancellationToken)) continue;
            } else {
                converter = image.GetProfileConverter(cancellationToken);
                if (converter == null) continue;
                profile = image.Metadata!.IccProfileData;
            }
            bytes += image.PixelBuffer.LongLength;
            if (bytes + OfficeIccPixelConverter.GetWorkingBytes(profile) > OfficeRasterGuards.MaxDecodedBytes) {
                throw new ArgumentException("The frames have color profiles that have to be converted to sRGB for this file, and copies of their pixels exceed the managed working-set limit. " +
                    "Set the Metadata of the frame images to null to write the stored color values as they are.", nameof(frames));
            }
            converted ??= frames.ToArray();
            converted[index] = new OfficeRasterFrame(image.ToSrgb(converter, cancellationToken), frame.Duration);
        }
        return converted == null ? frames : new OfficeRasterFrames(converted, frames.PlayCount);
    }

    private static bool IsValid(byte[]? profile, CancellationToken cancellationToken) =>
        profile != null && OfficeIccProfileValidator.TryValidate(profile, 0, profile.Length, cancellationToken);

    /// <summary>GIF and BMP can hold a profile, but hardly any program reads it there.</summary>
    private static bool CarriesColorProfile(OfficeImageExportFormat format) =>
        format is OfficeImageExportFormat.Png or OfficeImageExportFormat.Jpeg or OfficeImageExportFormat.Webp or OfficeImageExportFormat.Avif or OfficeImageExportFormat.Tiff;

    /// <summary>These files take exact black and white only, which no profile changes.</summary>
    private static bool IsBlackAndWhite(OfficeImageExportFormat format, OfficeRasterEncodingOptions options) =>
        format == OfficeImageExportFormat.Tiff && options.Tiff.Compression == OfficeTiffCompression.CcittGroup4;

    private static bool HasTransparency(byte[] pixels, CancellationToken cancellationToken) {
        for (int offset = 3; offset < pixels.Length; offset += 4) {
            if ((offset & 0xFFFF) == 3) cancellationToken.ThrowIfCancellationRequested();
            if (pixels[offset] != 255) return true;
        }
        return false;
    }
}
