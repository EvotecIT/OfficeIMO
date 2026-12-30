namespace OfficeIMO.Drawing;

/// <summary>Composes bounded YUV 4:2:0, 4:2:2, 4:4:4, identity RGB or monochrome planes into owned straight-alpha RGBA, cropped and turned for display.</summary>
/// <remarks>Converts channel values using CICP range/matrix metadata, then pictures with an ICC profile, wide-gamut and HDR pictures to sRGB.</remarks>
internal static partial class OfficeAvifColorConverter {
    internal static OfficeRasterImage Compose(OfficeAv1ReconstructedFrame frame, OfficeAvifColorDescription color,
        OfficeAv1ReconstructedFrame? alpha, OfficeRasterDecodeOptions options, int chromaSamplePosition = 0,
        OfficeAvifPresentation? presentation = null) =>
        Compose(frame, color, alpha, options, chromaSamplePosition, presentation, null, out _);

    /// <param name="frame">The decoded picture.</param>
    /// <param name="color">CICP values. The profile replaces its primaries and transfer function.</param>
    /// <param name="alpha">The decoded opacity, if any.</param>
    /// <param name="options">Limits and requested samples.</param>
    /// <param name="chromaSamplePosition">Chroma position from the sequence header.</param>
    /// <param name="presentation">Crop and orientation.</param>
    /// <param name="iccProfile">The ICC profile of the picture, if any.</param>
    /// <param name="colorNote">What to report when the colors are only approximated, otherwise null.</param>
    /// <param name="mixedColors">True when parts of the picture have different primaries or transfer functions, which only a profile can replace.</param>
    internal static OfficeRasterImage Compose(OfficeAv1ReconstructedFrame frame, OfficeAvifColorDescription color,
        OfficeAv1ReconstructedFrame? alpha, OfficeRasterDecodeOptions options, int chromaSamplePosition,
        OfficeAvifPresentation? presentation, byte[]? iccProfile, out string? colorNote, bool mixedColors = false) {
        options.Validate(); options.CancellationToken.ThrowIfCancellationRequested();
        if(frame.BitDepth is not (8 or 10 or 12) || (alpha!=null && alpha.BitDepth!=frame.BitDepth))
            throw new FormatException("Invalid or inconsistent AVIF composition bit depth.");
        if (!OfficeRasterGuards.TryEnsurePixelCount(frame.Width, frame.Height, options.MaxDecodedPixels, out int pixels) ||
            (frame.PlaneCount != 1 && frame.PlaneCount != 3) ||
            (alpha != null && (alpha.Width != frame.Width || alpha.Height != frame.Height || alpha.PlaneCount != 1)) ||
            pixels > options.MaximumInspectionWorkPixels)
            throw new FormatException("Invalid or unbounded AVIF composition planes.");
        presentation ??= new OfficeAvifPresentation(frame.Width, frame.Height);
        pixels = checked(presentation.Width * presentation.Height);
        long storage = frame.StorageBytes + (alpha?.StorageBytes ?? 0) + (long)pixels * 4;
        if (options.RetainedManagedBytes > OfficeRasterGuards.MaxDecodedBytes - storage)
            throw new FormatException("AVIF composition exceeds retained memory.");
        // A caller codec that takes over below reduces the same samples.
        if (options.DeepSamples != null) options.DeepSamples.SourceBits = frame.BitDepth;
        if (frame.PlaneCount == 3 && chromaSamplePosition != 0)
            throw new NotSupportedException("AVIF vertical and colocated chroma positions require a caller codec.");
        double kr = 0, kb = 0;
        bool identity = false;
        switch (color.Matrix) {
            case 0 when frame.PlaneCount == 3 && frame.SubsamplingX == 0 && frame.SubsamplingY == 0: identity = true; break;
            case 1: kr = .2126; kb = .0722; break;
            case 2: case 5: case 6: kr = .299; kb = .114; break;
            case 4: kr = .30; kb = .11; break;
            case 7: kr = .212; kb = .087; break;
            case 9: kr = .2627; kb = .0593; break;
            default: throw new NotSupportedException("Unsupported AVIF color matrix.");
        }
        int maximumSample=(1<<frame.BitDepth)-1,rangeScale=1<<(frame.BitDepth-8),biasUV=1<<(frame.BitDepth-1);
        double kg = 1 - kr - kb, yRange = color.FullRange ? maximumSample : 219*rangeScale, uvRange = color.FullRange ? maximumSample : 224*rangeScale;
        int biasY = color.FullRange ? 0 : 16*rangeScale;
        byte[] rgba = new byte[checked(pixels * 4)];
        ushort[]? deep = OfficeDeepSamples.Allocate(options.DeepSamples, presentation.Width, presentation.Height,
            options.RetainedManagedBytes + rgba.LongLength, storage - rgba.LongLength);
        // Other SDR code points keep their samples: BT.709 and unspecified pictures are shown as sRGB.
        // HDR with primaries that have no conversion is still tone-mapped, with its primaries taken as BT.709: a slightly
        // wrong hue, reported as an approximation, serves a document better than a missing picture.
        // Without memory for it, or when it does not fit the picture, a profile leaves the choice to the code points.
        OfficeIccPixelConverter? profile = iccProfile != null &&
            options.RetainedManagedBytes + storage + (deep?.LongLength ?? 0L) * sizeof(ushort) + OfficeIccPixelConverter.GetWorkingBytes(iccProfile) <= OfficeRasterGuards.MaxDecodedBytes
                ? OfficeIccPixelConverter.Create(iccProfile) : null;
        if (profile is { IsGray: true } && frame.PlaneCount != 1) profile = null;
        if (mixedColors && profile == null) throw new FormatException("AVIF grid tiles have different color descriptions.");
        bool hdr = profile == null && OfficeCodedColorConverter.IsHdr(color.Transfer);
        colorNote = hdr ? OfficeRasterDecodeInfo.HdrToneMappedMessage
            : iccProfile != null && profile == null ? OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage : null;
        // A caller that keeps the stored colors gets them only together with a profile that describes them.
        bool applyProfile = !options.KeepSourceColors;
        OfficeIccPixelConverter? matrix = applyProfile && profile is { HasMatrix: true, IsSrgb: false } ? profile : null;
        bool convert = hdr || (profile == null && color.Primaries is 9 or 12 && OfficeCodedColorConverter.IsSupported(color.Primaries, color.Transfer));
        var converter = convert ? new OfficeCodedColorConverter(color.Primaries, color.Transfer) : null;
        int left = presentation.Left, right = presentation.Right, bottom = presentation.Bottom, step = presentation.Step * 4;
        for (int pass = hdr ? 0 : 1; pass < 2; pass++) {
            for (int y = presentation.Top; y < bottom; y++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                int index = presentation.Index(left, y) * 4;
                for (int x = left; x < right; x++, index += step) {
                    double luma = (frame.Value(0, x, y) - biasY) / yRange, cb = 0, cr = 0;
                    if (frame.PlaneCount == 3) {
                        cb = Chroma(frame, 1, x, y);
                        cr = Chroma(frame, 2, x, y);
                    }
                    double r, g, b;
                    if (identity) {
                        // The planes hold green, blue and red, all with the luma range.
                        g = luma; b = (cb - biasY) / yRange; r = (cr - biasY) / yRange;
                    } else {
                        if (frame.PlaneCount == 3) { cb = (cb - biasUV) / uvRange; cr = (cr - biasUV) / uvRange; }
                        r = luma + 2 * (1 - kr) * cr;
                        g = luma - 2 * (kr * (1 - kr) * cr + kb * (1 - kb) * cb) / kg;
                        b = luma + 2 * (1 - kb) * cb;
                    }
                    byte opacity = alpha == null ? (byte)255 : (byte)((alpha.Value(0, x, y) * 255 + maximumSample / 2) / maximumSample);
                    if (pass == 0) {
                        if (deep == null ? opacity > 0 : alpha == null || alpha.Value(0, x, y) > 0) converter!.Measure(r, g, b);
                        continue;
                    }
                    if (converter != null) {
                        r = Unit(r); g = Unit(g); b = Unit(b);
                        converter.Convert(ref r, ref g, ref b);
                    } else matrix?.Convert(ref r, ref g, ref b);
                    rgba[index] = (byte)Channel(r, 255); rgba[index + 1] = (byte)Channel(g, 255); rgba[index + 2] = (byte)Channel(b, 255);
                    rgba[index + 3] = opacity;
                    if (deep == null) continue;
                    deep[index] = (ushort)Channel(r, 65535); deep[index + 1] = (ushort)Channel(g, 65535); deep[index + 2] = (ushort)Channel(b, 65535);
                    deep[index + 3] = alpha == null ? (ushort)65535 : (ushort)((alpha.Value(0, x, y) * 65535 + maximumSample / 2) / maximumSample);
                }
            }
        }
        options.CancellationToken.ThrowIfCancellationRequested();
        if (options.DeepSamples != null) options.DeepSamples.Rgba = deep;
        OfficeRasterImage image = OfficeRasterImage.FromOwnedRgba32(presentation.Width, presentation.Height, rgba);
        if (applyProfile && profile is { HasMatrix: false }) profile.Convert(image, options.DeepSamples, options.CancellationToken);
        return image;
    }

    private static double Chroma(OfficeAv1ReconstructedFrame frame, int plane, int x, int y) {
        if (frame.SubsamplingX == 0) return frame.Value(plane, x, y);
        int cx = x >> 1, cy = y >> 1, width = (frame.Width + 1) / 2, height = (frame.Height + 1) / 2;
        int ax = Math.Max(0, Math.Min(width - 1, cx + ((x & 1) == 0 ? -1 : 1)));
        if (frame.SubsamplingY == 0) return (3 * frame.Value(plane, cx, y) + frame.Value(plane, ax, y)) / 4.0;
        int ay = Math.Max(0, Math.Min(height - 1, cy + ((y & 1) == 0 ? -1 : 1)));
        return (9 * frame.Value(plane, cx, cy) + 3 * frame.Value(plane, ax, cy) +
            3 * frame.Value(plane, cx, ay) + frame.Value(plane, ax, ay)) / 16.0;
    }

    private static double Unit(double value) => Math.Max(0, Math.Min(1, value));

    private static double Channel(double value, int scale) => Math.Max(0, Math.Min(scale, Math.Floor(value * scale + .5)));
}
