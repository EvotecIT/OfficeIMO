namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterImageEncoder {
    /// <summary>
    /// Keeps the colors of a picture whose <see cref="OfficeRasterImage.Metadata"/> has a profile, when the caller names no metadata: an RGB profile is
    /// written with the pixels where the file can carry it, and everything else is converted to sRGB. sRGB and unusable profiles are left out.
    /// </summary>
    private static OfficeRasterImage FitColors(OfficeRasterImage image, OfficeImageExportFormat format, OfficeRasterEncodingOptions options, CancellationToken cancellationToken) {
        if (image.Metadata == null || IsBlackAndWhite(format, options) || options.Jpeg.Metadata.HasData || image.GetProfileConverter(cancellationToken) is not { } converter) return image;
        // AVIF stores gray pictures without color planes.
        if (converter.IsGray || !CarriesColorProfile(format) ||
            format == OfficeImageExportFormat.Avif && OfficeIccPixelConverter.HasOnlyGrayPixels(image.PixelBuffer, cancellationToken)) return image.ToSrgb(converter, cancellationToken);
        options.ColorProfile = image.Metadata.IccProfileData;
        return image;
    }

    /// <summary>Does the same for frames, which share one profile. Frames with different profiles are converted to sRGB.</summary>
    private static OfficeRasterFrames FitColors(OfficeRasterFrames frames, OfficeImageExportFormat format, OfficeRasterEncodingOptions options, CancellationToken cancellationToken) {
        if (IsBlackAndWhite(format, options)) return frames;
        byte[]? profile = frames[0].Image.Metadata?.IccProfileData;
        bool shared = profile != null && CarriesColorProfile(format), convert = false;
        var converters = new OfficeIccPixelConverter?[frames.Count];
        for (int index = 0; index < converters.Length; index++) {
            OfficeRasterImage image = frames[index].Image;
            converters[index] = image.GetProfileConverter(cancellationToken);
            convert |= converters[index] != null;
            shared = shared && converters[index] is { IsGray: false } && profile.AsSpan().SequenceEqual(image.Metadata!.IccProfileData);
        }
        if (!convert) return frames;
        if (shared) {
            options.ColorProfile = profile;
            return frames;
        }
        long bytes = 64L * 1024L;
        for (int index = 0; index < converters.Length; index++) bytes += frames[index].Image.PixelBuffer.LongLength * (converters[index] == null ? 1L : 2L);
        if (bytes > OfficeRasterGuards.MaxDecodedBytes) {
            throw new ArgumentException("The frames have color profiles that have to be converted to sRGB for this file, and copies of their pixels exceed the managed working-set limit. " +
                "Set the Metadata of the frame images to null to write the stored color values as they are.", nameof(frames));
        }
        var converted = new OfficeRasterFrame[frames.Count];
        for (int index = 0; index < converted.Length; index++) {
            OfficeRasterFrame frame = frames[index];
            converted[index] = converters[index] is { } converter ? new OfficeRasterFrame(frame.Image.ToSrgb(converter, cancellationToken), frame.Duration) : frame;
        }
        return new OfficeRasterFrames(converted, frames.PlayCount);
    }

    /// <summary>GIF and BMP can hold a profile, but hardly any program reads it there.</summary>
    private static bool CarriesColorProfile(OfficeImageExportFormat format) =>
        format is OfficeImageExportFormat.Png or OfficeImageExportFormat.Jpeg or OfficeImageExportFormat.Webp or OfficeImageExportFormat.Avif or OfficeImageExportFormat.Tiff;

    /// <summary>These files take exact black and white only, which no profile changes.</summary>
    private static bool IsBlackAndWhite(OfficeImageExportFormat format, OfficeRasterEncodingOptions options) =>
        format == OfficeImageExportFormat.Tiff && options.Tiff.Compression == OfficeTiffCompression.CcittGroup4;
}
