namespace OfficeIMO.Drawing;

/// <summary>Converts decoded pixels from the RGB or gray ICC profile of a picture to sRGB, for every raster format alike, and rows of CMYK inks.</summary>
/// <remarks>
/// Conversion is relative colorimetric, and colors outside sRGB are clipped. Matrix and gray profiles use prepared tables and also
/// convert samples of more than eight bits. Table-based (LUT) profiles convert eight-bit samples color by color.
/// </remarks>
internal sealed class OfficeIccPixelConverter {
    internal const int MaximumProfileBytes = 4 * 1024 * 1024;

    /// <summary>
    /// Upper bound of the memory a parsed profile and the conversion tables take, per profile byte and in total. Six transforms can
    /// share the bytes of one table and hold each as a double; the tables include the recent colors of <see cref="ConvertColors"/>.
    /// </summary>
    private const int ParsedBytesPerProfileByte = 49, TableBytes = 1 << 20;

    private const int TableSteps = 4096;
    private static readonly double[] SrgbByRoot = CreateSrgbTable();

    private readonly OfficeIccColorProfile _profile;
    private readonly double[]?[] _curves = new double[3][];
    private readonly double[] _matrix = new double[9];
    // The curves of the channels at each eight-bit level, and sRGB for each level of gray.
    private double[][]? _levels;
    private byte[]? _grayLevels;
    // Neighbouring pixels repeat colors, so a small table of recent results saves most conversions.
    private int[]? _recentKeys, _recentColors;

    private OfficeIccPixelConverter(OfficeIccColorProfile profile) {
        _profile = profile;
        if (!profile.HasMatrixInput) return;
        for (int channel = 0; channel < profile.ComponentCount; channel++) {
            // A gray column is the white point, which becomes sRGB white.
            profile.GetLinearSrgbColumn(channel, out _matrix[channel], out _matrix[channel + 3], out _matrix[channel + 6]);
        }
    }

    internal bool IsGray => _profile.ComponentCount == 1;

    /// <summary>True when the four bytes of a pixel are its CMYK inks.</summary>
    internal bool HasInks => _profile.ComponentCount == 4;

    /// <summary>True once rows were converted while a picture was decoded, so the decoded picture must not be converted again.</summary>
    internal bool HasConvertedRows { get; private set; }

    /// <summary>True when samples of any depth can be converted.</summary>
    internal bool HasMatrix => _profile.HasMatrixInput;

    /// <summary>
    /// True when a matrix or gray profile describes sRGB itself, where converting would only cost time and rounding.
    /// Samples cannot prove that for a table-based profile, so those always convert.
    /// </summary>
    internal bool IsSrgb { get; private set; }

    /// <summary>Returns null when the profile is damaged, unsupported or describes neither RGB nor gray.</summary>
    internal static OfficeIccPixelConverter? Create(byte[]? profileBytes) {
        if (profileBytes == null || profileBytes.Length > MaximumProfileBytes ||
            !OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile) ||
            profile == null || !(profile.ComponentCount == 3 ? HasColorSpace(profileBytes, "RGB ") : HasColorSpace(profileBytes, "GRAY"))) return null;
        var converter = new OfficeIccPixelConverter(profile);
        return converter.TryCompareWithSrgb() ? converter : null;
    }

    /// <summary>Returns null when the profile is damaged, unsupported or does not describe CMYK inks.</summary>
    internal static OfficeIccPixelConverter? CreateForInks(byte[]? profileBytes) =>
        profileBytes is { Length: <= MaximumProfileBytes } && HasColorSpace(profileBytes, "CMYK") &&
        OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile) && profile is { ComponentCount: 4 } &&
        profile.TryConvert(new double[4], OfficeIccRenderingIntent.RelativeColorimetric, out _) ? new OfficeIccPixelConverter(profile) : null;

    /// <summary>True when the profile header names the four-letter device color space. Other models can have as many components.</summary>
    internal static bool HasColorSpace(byte[]? profileBytes, string signature) => profileBytes is { Length: > 20 } &&
        profileBytes[16] == signature[0] && profileBytes[17] == signature[1] && profileBytes[18] == signature[2] && profileBytes[19] == signature[3];

    /// <summary>Largest profile that can be read and converted while <paramref name="retainedBytes"/> stay in memory, at least 1.</summary>
    internal static int GetMaximumProfileBytes(long retainedBytes) => (int)Math.Max(1, Math.Min(MaximumProfileBytes,
        (OfficeRasterGuards.MaxDecodedBytes - retainedBytes - TableBytes) / ParsedBytesPerProfileByte));

    internal static long GetWorkingBytes(byte[]? profileBytes) => (profileBytes?.LongLength ?? 0L) * ParsedBytesPerProfileByte + TableBytes;

    /// <summary>Converts the pixels in place.</summary>
    /// <returns>Null, or the reason to report when the pixels keep their colors because the profile cannot be applied.</returns>
    internal static string? Apply(OfficeRasterImage image, OfficeDeepSamples? deep, byte[]? profileBytes, long retainedBytes, CancellationToken cancellationToken) =>
        Apply(new[] { image }, deep, profileBytes, retainedBytes, cancellationToken);

    /// <summary>Converts the frames of one picture in place, all of which stay in memory.</summary>
    /// <returns>Null, or the reason to report when a frame keeps its colors because the profile cannot be applied.</returns>
    internal static string? Apply(OfficeRasterImage[] frames, OfficeDeepSamples? deep, byte[]? profileBytes, long retainedBytes, CancellationToken cancellationToken) {
        long working = retainedBytes + (deep?.Rgba?.LongLength ?? 0L) * sizeof(ushort) + GetWorkingBytes(profileBytes);
        foreach (OfficeRasterImage frame in frames) working += frame.PixelBuffer.LongLength;
        if (working > OfficeRasterGuards.MaxDecodedBytes || Create(profileBytes) is not { } converter) return OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage;
        string? note = null;
        foreach (OfficeRasterImage frame in frames) {
            if (converter.IsGray && !HasOnlyGrayPixels(frame.PixelBuffer, cancellationToken)) note = OfficeRasterDecodeInfo.ColorProfileNotAppliedMessage;
            else converter.Convert(frame, deep, cancellationToken);
        }
        return note;
    }

    /// <summary>True when <see cref="Apply(OfficeRasterImage, OfficeDeepSamples, byte[], long, CancellationToken)"/> would convert the picture.</summary>
    internal static bool CanApply(OfficeRasterImage image, byte[]? profileBytes, long retainedBytes, CancellationToken cancellationToken) =>
        retainedBytes + image.PixelBuffer.LongLength + GetWorkingBytes(profileBytes) <= OfficeRasterGuards.MaxDecodedBytes &&
        Create(profileBytes) is { } converter && (!converter.IsGray || HasOnlyGrayPixels(image.PixelBuffer, cancellationToken));

    /// <summary>Converts samples from 0 to 1 with a matrix or gray profile. Gray is read from <paramref name="r"/>.</summary>
    internal void Convert(ref double r, ref double g, ref double b) {
        double red = Interpolate(Curve(0), r);
        if (IsGray) {
            r = g = b = Srgb(red);
            return;
        }
        double green = Interpolate(Curve(1), g), blue = Interpolate(Curve(2), b);
        r = Srgb(_matrix[0] * red + _matrix[1] * green + _matrix[2] * blue);
        g = Srgb(_matrix[3] * red + _matrix[4] * green + _matrix[5] * blue);
        b = Srgb(_matrix[6] * red + _matrix[7] * green + _matrix[8] * blue);
    }

    internal void Convert(OfficeRasterImage image, OfficeDeepSamples? deep, CancellationToken cancellationToken) {
        if (IsSrgb) return;
        byte[] pixels = image.PixelBuffer;
        if (!HasMatrix) {
            if (deep != null) deep.Rgba = null; // Table-based profiles give eight-bit colors.
            ConvertColors(pixels, 0, pixels.Length, cancellationToken);
            return;
        }
        if (deep?.Rgba is { } samples) {
            for (int offset = 0; offset < samples.Length; offset += 4) {
                if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                double r = samples[offset] / 65535D, g = samples[offset + 1] / 65535D, b = samples[offset + 2] / 65535D;
                Convert(ref r, ref g, ref b);
                samples[offset] = (ushort)(r * 65535 + .5); samples[offset + 1] = (ushort)(g * 65535 + .5); samples[offset + 2] = (ushort)(b * 65535 + .5);
                pixels[offset] = (byte)(r * 255 + .5); pixels[offset + 1] = (byte)(g * 255 + .5); pixels[offset + 2] = (byte)(b * 255 + .5);
            }
            return;
        }
        ConvertBytes(pixels, 0, pixels.Length, cancellationToken);
    }

    /// <summary>Converts a row of pixels in place, from RGBA or from the inks of a CMYK picture. All rows share the prepared tables.</summary>
    internal void ConvertRow(byte[] pixels, int length, CancellationToken cancellationToken) {
        HasConvertedRows = true;
        if (HasInks) ConvertInks(pixels, length, cancellationToken);
        else if (HasMatrix) ConvertBytes(pixels, 0, length, cancellationToken);
        else ConvertColors(pixels, 0, length, cancellationToken);
    }

    private void ConvertInks(byte[] pixels, int length, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var inks = new double[4];
        if (_recentKeys == null) {
            // Every key is possible here. An empty slot holds zero, a key of the first slot, which starts with a key of another slot instead.
            _recentKeys = new int[1 << 16];
            _recentKeys[0] = 1;
        }
        int[] keys = _recentKeys, colors = _recentColors ??= new int[1 << 16];
        for (int offset = 0; offset < length; offset += 4) {
            int cyan = pixels[offset], magenta = pixels[offset + 1], yellow = pixels[offset + 2], black = pixels[offset + 3];
            int key = cyan << 24 | magenta << 16 | yellow << 8 | black;
            int slot = GetRecentSlot(key);
            if (keys[slot] != key) {
                inks[0] = cyan / 255D; inks[1] = magenta / 255D; inks[2] = yellow / 255D; inks[3] = black / 255D;
                int light = 255 - black;
                colors[slot] = TryConvert(inks, out OfficeColor color) ? color.R << 16 | color.G << 8 | color.B
                    : (255 - cyan) * light / 255 << 16 | (255 - magenta) * light / 255 << 8 | (255 - yellow) * light / 255;
                keys[slot] = key;
            }
            int converted = colors[slot];
            pixels[offset] = (byte)(converted >> 16); pixels[offset + 1] = (byte)(converted >> 8); pixels[offset + 2] = (byte)converted;
            pixels[offset + 3] = byte.MaxValue;
        }
    }

    private static int GetRecentSlot(int key) => (int)((uint)(key * -1640531527) >> 16);

    private void PrepareLevels() {
        var red = new double[256];
        var gray = new byte[256];
        double[] green = IsGray ? red : new double[256], blue = IsGray ? red : new double[256];
        for (int level = 0; level < 256; level++) {
            red[level] = _profile.EvaluateToneCurve(0, level / 255D);
            if (IsGray) {
                gray[level] = (byte)(Srgb(red[level]) * 255 + .5);
                continue;
            }
            green[level] = _profile.EvaluateToneCurve(1, level / 255D);
            blue[level] = _profile.EvaluateToneCurve(2, level / 255D);
        }
        _grayLevels = gray;
        _levels = new[] { red, green, blue };
    }

    private void ConvertBytes(byte[] pixels, int start, int length, CancellationToken cancellationToken) {
        if (_levels == null) PrepareLevels();
        double[] m = _matrix, red = _levels![0], green = _levels[1], blue = _levels[2];
        byte[] gray = _grayLevels!;
        for (int offset = start, end = start + length; offset < end; offset += 4) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (IsGray) {
                pixels[offset] = pixels[offset + 1] = pixels[offset + 2] = gray[pixels[offset]];
                continue;
            }
            double r = red[pixels[offset]], g = green[pixels[offset + 1]], b = blue[pixels[offset + 2]];
            pixels[offset] = (byte)(Srgb(m[0] * r + m[1] * g + m[2] * b) * 255 + .5);
            pixels[offset + 1] = (byte)(Srgb(m[3] * r + m[4] * g + m[5] * b) * 255 + .5);
            pixels[offset + 2] = (byte)(Srgb(m[6] * r + m[7] * g + m[8] * b) * 255 + .5);
        }
    }

    private void ConvertColors(byte[] pixels, int start, int length, CancellationToken cancellationToken) {
        var components = new double[3];
        int[] keys = _recentKeys ??= new int[1 << 16], colors = _recentColors ??= new int[1 << 16];
        for (int offset = start, end = start + length; offset < end; offset += 4) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            int key = pixels[offset] << 16 | pixels[offset + 1] << 8 | pixels[offset + 2];
            int slot = GetRecentSlot(key);
            if (keys[slot] != key + 1) {
                components[0] = pixels[offset] / 255D; components[1] = pixels[offset + 1] / 255D; components[2] = pixels[offset + 2] / 255D;
                colors[slot] = TryConvert(components, out OfficeColor color) ? color.R << 16 | color.G << 8 | color.B : key;
                keys[slot] = key + 1;
            }
            int converted = colors[slot];
            pixels[offset] = (byte)(converted >> 16); pixels[offset + 1] = (byte)(converted >> 8); pixels[offset + 2] = (byte)converted;
        }
    }

    /// <summary>Returns false when the profile cannot convert ordinary colors.</summary>
    private bool TryCompareWithSrgb() {
        var components = new double[3];
        IsSrgb = HasMatrix;
        for (int sample = 0; sample < 125 + 3 * 256; sample++) {
            // Mixed colors check how the channels combine, then every level of each channel checks its whole curve.
            int red = sample / 25 * 255 / 4, green = sample / 5 % 5 * 255 / 4, blue = sample % 5 * 255 / 4;
            if (sample >= 125) {
                int channel = (sample - 125) / 256, level = (sample - 125) % 256;
                red = channel == 0 ? level : 0; green = channel == 1 ? level : 0; blue = channel == 2 ? level : 0;
            }
            if (IsGray) red = green = blue = sample % 256;
            components[0] = red / 255D; components[1] = green / 255D; components[2] = blue / 255D;
            if (!TryConvert(components, out OfficeColor color)) return false;
            IsSrgb &= Math.Abs(color.R - red) <= 1 && Math.Abs(color.G - green) <= 1 && Math.Abs(color.B - blue) <= 1;
        }
        return true;
    }

    private bool TryConvert(double[] components, out OfficeColor color) =>
        _profile.TryConvert(components, OfficeIccRenderingIntent.RelativeColorimetric, out color);

    internal static bool HasOnlyGrayPixels(byte[] pixels, CancellationToken cancellationToken) {
        for (int offset = 0; offset < pixels.Length; offset += 4) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (pixels[offset] != pixels[offset + 1] || pixels[offset] != pixels[offset + 2]) return false;
        }
        return true;
    }

    private double[] Curve(int channel) {
        if (_curves[channel] is { } known) return known;
        var table = new double[TableSteps + 1];
        for (int i = 0; i <= TableSteps; i++) table[i] = _profile.EvaluateToneCurve(channel, i / (double)TableSteps);
        return _curves[channel] = table;
    }

    // Spacing by the square root of light keeps the error of the table far below one 16-bit step.
    private static double Srgb(double linear) => linear <= 0 ? 0 : linear >= 1 ? 1 : Interpolate(SrgbByRoot, Math.Sqrt(linear));

    private static double[] CreateSrgbTable() {
        var table = new double[TableSteps + 1];
        for (int i = 0; i <= TableSteps; i++) {
            double linear = i / (double)TableSteps * (i / (double)TableSteps);
            table[i] = linear <= .0031308 ? 12.92 * linear : 1.055 * Math.Pow(linear, 1 / 2.4) - .055;
        }
        return table;
    }

    private static double Interpolate(double[] table, double value) {
        double position = Math.Max(0, Math.Min(1, value)) * TableSteps;
        int index = Math.Min(TableSteps - 1, (int)position);
        return table[index] + (table[index + 1] - table[index]) * (position - index);
    }
}
