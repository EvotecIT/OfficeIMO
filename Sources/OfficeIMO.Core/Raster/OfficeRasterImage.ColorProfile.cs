namespace OfficeIMO.Drawing;

public sealed partial class OfficeRasterImage {
    /// <summary>
    /// The conversion to sRGB of a picture whose <see cref="Metadata"/> carries a profile with other colors. Null when the pixels are sRGB already
    /// or the profile does not describe them: a CMYK or damaged profile, or a gray profile on colored pixels.
    /// </summary>
    /// <exception cref="ArgumentException">The profile cannot be read within the memory limit, so nobody can tell.</exception>
    internal OfficeIccPixelConverter? GetProfileConverter(CancellationToken cancellationToken) {
        if (!HasRelatedProfile) return null;
        if (!CanReadProfile) throw ProfileMemoryException();
        return OfficeIccPixelConverter.Create(Metadata!.IccProfileData) is { IsSrgb: false } converter && IsDescribedBy(converter, cancellationToken) ? converter : null;
    }

    /// <summary>True when the header of the profile names the color model of the pixels.</summary>
    internal bool HasRelatedProfile => Metadata is { IccProfileData: { Length: <= OfficeIccPixelConverter.MaximumProfileBytes } profile, IccProfileIsUnrelated: false } &&
        (OfficeIccPixelConverter.HasColorSpace(profile, "RGB ") || OfficeIccPixelConverter.HasColorSpace(profile, "GRAY"));

    internal bool HasRelatedRgbProfile => HasRelatedProfile && OfficeIccPixelConverter.HasColorSpace(Metadata!.IccProfileData, "RGB ");

    /// <summary>False when the tables of the profile do not fit into memory next to the pixels.</summary>
    internal bool CanReadProfile =>
        _pixels.LongLength + OfficeIccPixelConverter.GetWorkingBytes(Metadata?.IccProfileData) <= OfficeRasterGuards.MaxDecodedBytes;

    /// <summary>A gray profile says nothing about colored pixels.</summary>
    internal bool IsDescribedBy(OfficeIccPixelConverter converter, CancellationToken cancellationToken) =>
        !converter.IsGray || OfficeIccPixelConverter.HasOnlyGrayPixels(_pixels, cancellationToken);

    private static ArgumentException ProfileMemoryException() =>
        new("The picture has a color profile that has to be converted to sRGB here, and that exceeds the managed working-set limit. " +
            "Set Metadata to null to use the stored color values as they are.");

    /// <summary>Returns this image, or a copy in sRGB when it has a profile with other colors, for uses that read the pixels as sRGB.</summary>
    internal OfficeRasterImage ToSrgb(CancellationToken cancellationToken = default) =>
        GetProfileConverter(cancellationToken) is { } converter ? ToSrgb(converter, cancellationToken) : this;

    /// <summary>Gives a result made from this image's pixels the profile that describes them, and none of the other metadata.</summary>
    internal OfficeRasterImage WithColorProfile(OfficeRasterImage result) {
        result.SourceBits = SourceBits;
        if (Metadata?.IccProfileData is { } profile) {
            result.Metadata = OfficeImageMetadata.FromColorProfile(profile);
            result.Metadata.IccProfileIsUnrelated = Metadata.IccProfileIsUnrelated;
        }
        return result;
    }

    /// <summary>Returns a copy in sRGB, without the profile.</summary>
    internal OfficeRasterImage ToSrgb(OfficeIccPixelConverter converter, CancellationToken cancellationToken) {
        // The picture, its copy and the tables of the profile are in memory together.
        if (_pixels.LongLength * 2L + OfficeIccPixelConverter.GetWorkingBytes(Metadata?.IccProfileData) > OfficeRasterGuards.MaxDecodedBytes) throw ProfileMemoryException();
        OfficeRasterImage copy = Clone();
        copy.ConvertToSrgb(converter, cancellationToken);
        return copy;
    }

    private void ConvertToSrgb(OfficeIccPixelConverter converter, CancellationToken cancellationToken) {
        converter.Convert(this, null, cancellationToken);
        RemoveProfile();
    }

    private void RemoveProfile() {
        // The caller may hold on to the metadata object, so it stays as it is.
        OfficeImageMetadata? metadata = Metadata?.Clone();
        if (metadata != null) metadata.IccProfile = null;
        Metadata = metadata;
    }

    /// <summary>Brings this image and one to draw onto it into the same color space: their common profile, or else sRGB.</summary>
    private OfficeRasterImage MatchColors(OfficeRasterImage image, CancellationToken cancellationToken) {
        if (ReferenceEquals(image, this)) return image;
        cancellationToken.ThrowIfCancellationRequested();
        byte[]? own = Metadata?.IccProfileData, other = image.Metadata?.IccProfileData;
        if (own == null && other == null || HasRelatedRgbProfile && image.HasRelatedRgbProfile && own.AsSpan().SequenceEqual(other)) return image;
        OfficeIccPixelConverter? target = GetProfileConverter(cancellationToken), source = image.GetProfileConverter(cancellationToken);
        if (source != null) image = image.ToSrgb(source, cancellationToken);
        // Stopping halfway would leave two kinds of colors in one picture.
        if (target != null) ConvertToSrgb(target, CancellationToken.None);
        return image;
    }

    /// <summary>Converts this image to sRGB before a color is drawn onto it. Black and white are the same in every profile and need no conversion.</summary>
    private void MatchColors(OfficeColor color, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (Metadata?.IccProfileData != null && DependsOnProfile(color) && GetProfileConverter(cancellationToken) is { } converter)
            ConvertToSrgb(converter, CancellationToken.None);
    }

    /// <summary>Returns this image, or a copy in sRGB when the background color would mean something else in its profile.</summary>
    private OfficeRasterImage MatchBackground(OfficeColor? background, CancellationToken cancellationToken) =>
        background is { } color && DependsOnProfile(color) && GetProfileConverter(cancellationToken) is { } converter ? ToSrgb(converter, cancellationToken) : this;

    internal static bool DependsOnProfile(OfficeColor color) =>
        color.A != 0 && !(color.R == color.G && color.G == color.B && color.R is 0 or 255);
}
