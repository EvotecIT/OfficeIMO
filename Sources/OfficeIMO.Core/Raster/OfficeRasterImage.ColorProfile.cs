namespace OfficeIMO.Drawing;

public sealed partial class OfficeRasterImage {
    /// <summary>
    /// The conversion to sRGB of a picture whose <see cref="Metadata"/> carries a profile with other colors. Null when the pixels are sRGB already
    /// or the profile does not describe them: a CMYK or damaged profile, or a gray profile on colored pixels.
    /// </summary>
    internal OfficeIccPixelConverter? GetProfileConverter(CancellationToken cancellationToken) {
        if (Metadata is not { IccProfileData: { } profile, IccProfileIsUnrelated: false } ||
            _pixels.LongLength + OfficeIccPixelConverter.GetWorkingBytes(profile) > OfficeRasterGuards.MaxDecodedBytes ||
            OfficeIccPixelConverter.Create(profile) is not { IsSrgb: false } converter) return null;
        return converter.IsGray && !OfficeIccPixelConverter.HasOnlyGrayPixels(_pixels, cancellationToken) ? null : converter;
    }

    /// <summary>Returns this image, or a copy in sRGB when it has a profile with other colors, for uses that read the pixels as sRGB.</summary>
    internal OfficeRasterImage ToSrgb(CancellationToken cancellationToken = default) =>
        GetProfileConverter(cancellationToken) is { } converter ? ToSrgb(converter, cancellationToken) : this;

    /// <summary>Gives a result made from this image's pixels the profile that describes them, and none of the other metadata.</summary>
    internal OfficeRasterImage WithColorProfile(OfficeRasterImage result) {
        if (Metadata?.IccProfileData is { } profile) {
            result.Metadata = OfficeImageMetadata.FromColorProfile(profile);
            result.Metadata.IccProfileIsUnrelated = Metadata.IccProfileIsUnrelated;
        }
        return result;
    }

    /// <summary>Returns a copy in sRGB, without the profile.</summary>
    internal OfficeRasterImage ToSrgb(OfficeIccPixelConverter converter, CancellationToken cancellationToken) {
        if (!CanCopyPixels) {
            throw new ArgumentException("The picture has a color profile that has to be converted to sRGB here, and a copy of its pixels exceeds the managed working-set limit. " +
                "Set Metadata to null to use the stored color values as they are.");
        }
        OfficeRasterImage copy = Clone();
        copy.ConvertToSrgb(converter, cancellationToken);
        return copy;
    }

    private void ConvertToSrgb(OfficeIccPixelConverter converter, CancellationToken cancellationToken) {
        converter.Convert(this, null, cancellationToken);
        // The caller may hold on to the metadata object, so it stays as it is.
        OfficeImageMetadata? metadata = Metadata?.Clone();
        if (metadata != null) metadata.IccProfile = null;
        Metadata = metadata;
    }

    /// <summary>Brings this image and one to draw onto it into the same color space: their common profile, or else sRGB.</summary>
    private OfficeRasterImage MatchColors(OfficeRasterImage image, CancellationToken cancellationToken) {
        if (ReferenceEquals(image, this)) return image;
        byte[]? own = Metadata?.IccProfileData, other = image.Metadata?.IccProfileData;
        if (own == null && other == null || own != null && other != null && own.AsSpan().SequenceEqual(other) &&
            Metadata!.IccProfileIsUnrelated == image.Metadata!.IccProfileIsUnrelated) return image;
        OfficeIccPixelConverter? target = GetProfileConverter(cancellationToken), source = image.GetProfileConverter(cancellationToken);
        if (source != null) image = image.ToSrgb(source, cancellationToken);
        // Stopping halfway would leave two kinds of colors in one picture.
        if (target != null) ConvertToSrgb(target, CancellationToken.None);
        return image;
    }

    /// <summary>Converts this image to sRGB before a color is drawn onto it. Black and white are the same in every profile and need no conversion.</summary>
    private void MatchColors(OfficeColor color, CancellationToken cancellationToken) {
        if (Metadata?.IccProfileData != null && DependsOnProfile(color) && GetProfileConverter(cancellationToken) is { } converter)
            ConvertToSrgb(converter, CancellationToken.None);
    }

    /// <summary>Returns this image, or a copy in sRGB when the background color would mean something else in its profile.</summary>
    private OfficeRasterImage MatchBackground(OfficeColor? background, CancellationToken cancellationToken) =>
        background is { } color && DependsOnProfile(color) && GetProfileConverter(cancellationToken) is { } converter ? ToSrgb(converter, cancellationToken) : this;

    private static bool DependsOnProfile(OfficeColor color) =>
        color.A != 0 && !(color.R == color.G && color.G == color.B && color.R is 0 or 255);
}
