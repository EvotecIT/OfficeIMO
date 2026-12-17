namespace OfficeIMO.Drawing;

/// <summary>Reason a packed ICC raster conversion did not produce sRGB pixels.</summary>
public enum OfficeIccRasterConversionStatus {
    /// <summary>Every source pixel was converted.</summary>
    Converted,
    /// <summary>The profile exceeds the requested parser input limit.</summary>
    ProfileLimitExceeded,
    /// <summary>The image dimensions exceed the requested pixel limit.</summary>
    PixelLimitExceeded,
    /// <summary>The source, parsed profile, and destination cannot fit the declared managed budget.</summary>
    AllocationLimitExceeded,
    /// <summary>The profile is malformed or has no supported device-to-PCS transform.</summary>
    UnsupportedProfile,
    /// <summary>The source buffer is not tightly packed 8-bit samples for the profile's components.</summary>
    InvalidSamples,
    /// <summary>A supported profile could not convert at least one source pixel.</summary>
    ConversionFailed
}

/// <summary>Limits and rendering intent for explicit packed-sample ICC conversion.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeIccRasterConversionOptions {
    /// <summary>Largest accepted value of <see cref="MaxProfileBytes"/>: 4 MiB.</summary>
    public static int MaxProfileBytesCeiling => 4 * 1024 * 1024;

    /// <summary>Maximum accepted profile length; at most <see cref="MaxProfileBytesCeiling"/>.</summary>
    public int MaxProfileBytes { get; set; } = MaxProfileBytesCeiling;

    /// <summary>Maximum number of source pixels; at most 50 million.</summary>
    public long MaxPixels { get; set; } = 4_000_000L;

    /// <summary>Maximum accounted source, profile, parser, and destination bytes; at most 256 MiB.</summary>
    public long MaxManagedBytes { get; set; } = OfficeRasterGuards.MaxDecodedBytes;

    /// <summary>ICC rendering intent applied to every device sample.</summary>
    public OfficeIccRenderingIntent RenderingIntent { get; set; } = OfficeIccRenderingIntent.RelativeColorimetric;

    /// <summary>Creates an independent copy of these settings. Values are validated when a conversion uses them.</summary>
    public OfficeIccRasterConversionOptions Clone() => new OfficeIccRasterConversionOptions {
        MaxProfileBytes = MaxProfileBytes,
        MaxPixels = MaxPixels,
        MaxManagedBytes = MaxManagedBytes,
        RenderingIntent = RenderingIntent
    };

    internal void Validate() {
        if (MaxProfileBytes < 1 || MaxProfileBytes > MaxProfileBytesCeiling) throw new ArgumentOutOfRangeException(nameof(MaxProfileBytes));
        if (MaxPixels < 1L || MaxPixels > OfficeRasterGuards.MaxPixels) throw new ArgumentOutOfRangeException(nameof(MaxPixels));
        if (MaxManagedBytes < 1L || MaxManagedBytes > OfficeRasterGuards.MaxDecodedBytes) throw new ArgumentOutOfRangeException(nameof(MaxManagedBytes));
        if (RenderingIntent < OfficeIccRenderingIntent.Perceptual || RenderingIntent > OfficeIccRenderingIntent.AbsoluteColorimetric) {
            throw new ArgumentOutOfRangeException(nameof(RenderingIntent), "Rendering intent is unsupported.");
        }
    }
}

/// <summary>Converts bounded, tightly packed 8-bit RGB, CMYK, or three-to-eight-channel device samples to opaque sRGB.</summary>
/// <remarks>
/// This API accepts raw device samples and ICC bytes supplied by the caller. It does not extract
/// metadata from encoded images, alter the source buffer, or change image optimizer metadata reports.
/// Alpha, planar samples, higher bit depths, and implicit device-color conversion are outside this contract.
/// </remarks>
public static partial class OfficeIccRasterConverter {
    /// <summary>Attempts one complete conversion, returning a typed rejection instead of partial pixels.</summary>
    public static OfficeIccRasterConversionStatus TryConvertToSrgb(
        byte[] deviceSamples,
        int width,
        int height,
        byte[] profileBytes,
        OfficeIccRasterConversionOptions? options,
        out OfficeRasterImage? image,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(deviceSamples);
        ArgumentNullException.ThrowIfNull(profileBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);
        OfficeIccRasterConversionOptions effective = options?.Clone() ?? new OfficeIccRasterConversionOptions();
        effective.Validate();
        image = null;
        cancellationToken.ThrowIfCancellationRequested();
        if (profileBytes.Length == 0) {
            return OfficeIccRasterConversionStatus.UnsupportedProfile;
        }
        if (profileBytes.Length > effective.MaxProfileBytes) {
            return OfficeIccRasterConversionStatus.ProfileLimitExceeded;
        }
        long pixels = (long)width * height;
        if (pixels > effective.MaxPixels || pixels > OfficeRasterGuards.MaxPixels) {
            return OfficeIccRasterConversionStatus.PixelLimitExceeded;
        }
        // Profile parsing can expand LUT entries into doubles. Reserve a conservative upper bound
        // before invoking the parser so a caller cannot bypass the managed allocation policy.
        long outputBytes = checked(pixels * 4L);
        long parserAllowance = checked((long)profileBytes.Length * 32L + 4096L);
        if (ExceedsBudget(deviceSamples.LongLength, profileBytes.LongLength, outputBytes,
                parserAllowance, effective.MaxManagedBytes)) {
            return OfficeIccRasterConversionStatus.AllocationLimitExceeded;
        }
        if (!OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile) || profile == null) {
            return OfficeIccRasterConversionStatus.UnsupportedProfile;
        }
        int channels = profile.ComponentCount;
        if (channels < 3 || channels > 8) {
            return OfficeIccRasterConversionStatus.UnsupportedProfile;
        }
        if (deviceSamples.LongLength != pixels * channels) {
            return OfficeIccRasterConversionStatus.InvalidSamples;
        }
        if (ExceedsBudget(deviceSamples.LongLength, profileBytes.LongLength, outputBytes,
                Math.Max(parserAllowance, profile.RetainedByteCount), effective.MaxManagedBytes)) {
            return OfficeIccRasterConversionStatus.AllocationLimitExceeded;
        }
        cancellationToken.ThrowIfCancellationRequested();
        var converted = new byte[checked((int)outputBytes)];
        var components = new double[channels];
        for (long pixel = 0L; pixel < pixels; pixel++) {
            if ((pixel & 4095L) == 0L) cancellationToken.ThrowIfCancellationRequested();
            int source = checked((int)(pixel * channels));
            for (int channel = 0; channel < channels; channel++) {
                components[channel] = deviceSamples[source + channel] / 255D;
            }
            if (!profile.TryConvert(components, effective.RenderingIntent, out OfficeColor color)) {
                return OfficeIccRasterConversionStatus.ConversionFailed;
            }
            int target = checked((int)(pixel * 4L));
            converted[target] = color.R;
            converted[target + 1] = color.G;
            converted[target + 2] = color.B;
            converted[target + 3] = 255;
        }
        image = OfficeRasterImage.FromOwnedRgba32(width, height, converted);
        return OfficeIccRasterConversionStatus.Converted;
    }

    private static bool ExceedsBudget(long source, long profile, long output, long parser, long maximum) {
        try {
            return checked(source + profile + output + parser) > maximum;
        } catch (OverflowException) {
            return true;
        }
    }
}
