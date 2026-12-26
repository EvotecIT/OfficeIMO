namespace OfficeIMO.Drawing;

/// <summary>Converts R'G'B' samples described by CICP code points to sRGB, for AVIF and HEIC alike.</summary>
/// <remarks>
/// <para>PQ and HLG pictures are tone-mapped with the EETF of Report ITU-R BT.2408-7, Annex 5, applied to R', G' and B'.
/// The target peak is HDR reference white, 203 cd/m2, which becomes sRGB white. The black level is zero, so step 3 adds no lift.
/// The mastering peak LW is measured: the brightest color component of the picture, so no highlight is cut off.</para>
/// <para>PQ and HLG transfer functions and the HLG OOTF (system gamma 1.2 at 1000 cd/m2) follow Recommendation ITU-R BT.2100-3,
/// Tables 4 and 5. Colors outside sRGB are clipped after the change of primaries.</para>
/// <para>HDR input needs two passes: <see cref="Measure"/> for every visible pixel, then <see cref="Convert"/>.</para>
/// </remarks>
internal sealed class OfficeCodedColorConverter {
    private const double ReferenceWhite = 203, HlgPeak = 1000;
    private const int TableSteps = 4096;
    private readonly int _primaries, _transfer;
    private readonly double[]? _signalToLight;
    private double[]? _toneMap;
    private double _peak;

    internal OfficeCodedColorConverter(int primaries, int transfer) {
        _primaries = primaries;
        _transfer = transfer;
        if (!IsHdr(transfer)) return;
        _signalToLight = new double[TableSteps + 1];
        for (int i = 0; i <= TableSteps; i++)
            _signalToLight[i] = transfer == 16 ? PqToLight(i / (double)TableSteps) : HlgToSceneLight(i / (double)TableSteps);
    }

    internal static bool IsHdr(int transfer) => transfer is 16 or 18;

    /// <summary>True when primaries and transfer have a defined conversion; 2 means the file leaves the value open.</summary>
    internal static bool IsSupported(int primaries, int transfer) =>
        primaries is 1 or 2 or 9 or 12 && (transfer is 1 or 2 or 6 or 13 or 14 or 15 || IsHdr(transfer));

    /// <summary>Raises the measured peak of an HDR picture. Fully transparent pixels are left out: nobody sees their color.</summary>
    internal void Measure(double r, double g, double b) {
        ToDisplayLight(ref r, ref g, ref b);
        _peak = Math.Max(_peak, Math.Max(r, Math.Max(g, b)));
    }

    /// <summary>Writes one sRGB pixel, leaving alpha alone. Samples are nonlinear values from 0 to 1.</summary>
    internal void Convert(double r, double g, double b, byte[] rgba, int index) {
        if (_signalToLight == null) {
            r = SdrToLinear(r); g = SdrToLinear(g); b = SdrToLinear(b);
        } else {
            _toneMap ??= CreateToneMap(_peak);
            ToDisplayLight(ref r, ref g, ref b);
            r = ToneMap(r); g = ToneMap(g); b = ToneMap(b);
        }
        double sr = r, sg = g, sb = b;
        if (_primaries == 12) {
            sr = 1.2249401763 * r - .2249401763 * g;
            sg = -.0420569547 * r + 1.0420569547 * g;
            sb = -.0196375546 * r - .0786360456 * g + 1.0982736002 * b;
        } else if (_primaries == 9) {
            sr = 1.6604910021 * r - .5876411388 * g - .0728498633 * b;
            sg = -.1245504745 * r + 1.1328998971 * g - .0083494226 * b;
            sb = -.0181507634 * r - .1005788980 * g + 1.1187296614 * b;
        }
        rgba[index] = Srgb(sr); rgba[index + 1] = Srgb(sg); rgba[index + 2] = Srgb(sb);
    }

    // Display light in cd/m2.
    private void ToDisplayLight(ref double r, ref double g, ref double b) {
        r = Interpolate(_signalToLight!, r); g = Interpolate(_signalToLight!, g); b = Interpolate(_signalToLight!, b);
        if (_transfer == 16) return;
        double y = _primaries switch {
            12 => .2289745641 * r + .6917385218 * g + .0792869141 * b,
            9 => .2627 * r + .6780 * g + .0593 * b,
            _ => .2126 * r + .7152 * g + .0722 * b
        };
        double gain = y > 0 ? HlgPeak * Math.Pow(y, .2) : 0;
        r *= gain; g *= gain; b *= gain;
    }

    // The table is spaced by the fourth root of light, which keeps its error far below one 8-bit step in the shadows.
    private double ToneMap(double light) => Interpolate(_toneMap!, _peak > 0 ? Math.Sqrt(Math.Sqrt(light / _peak)) : 0);

    private static double[] CreateToneMap(double peak) {
        var table = new double[TableSteps + 1];
        double white = LightToPq(peak), target = LightToPq(ReferenceWhite) / white, knee = 1.5 * target - .5;
        for (int i = 0; i <= TableSteps; i++) {
            double root = i / (double)TableSteps, light = peak * root * root * root * root;
            if (peak > ReferenceWhite) {
                double e = LightToPq(light) / white;
                if (e >= knee) {
                    double t = Math.Min(1, (e - knee) / (1 - knee)), t2 = t * t, t3 = t2 * t;
                    e = (2 * t3 - 3 * t2 + 1) * knee + (t3 - 2 * t2 + t) * (1 - knee) + (-2 * t3 + 3 * t2) * target;
                    light = PqToLight(e * white);
                }
            }
            table[i] = light / ReferenceWhite;
        }
        return table;
    }

    private static double Interpolate(double[] table, double value) {
        double position = Math.Max(0, Math.Min(1, value)) * TableSteps;
        int index = Math.Min(TableSteps - 1, (int)position);
        return table[index] + (table[index + 1] - table[index]) * (position - index);
    }

    private const double M1 = 2610 / 16384D, M2 = 2523 / 4096D * 128, C1 = 3424 / 4096D, C2 = 2413 / 4096D * 32, C3 = 2392 / 4096D * 32;

    private static double PqToLight(double signal) {
        double p = Math.Pow(signal, 1 / M2);
        return 10000 * Math.Pow(Math.Max(p - C1, 0) / (C2 - C3 * p), 1 / M1);
    }

    private static double LightToPq(double light) {
        double y = Math.Pow(light / 10000, M1);
        return Math.Pow((C1 + C2 * y) / (1 + C3 * y), M2);
    }

    private static double HlgToSceneLight(double signal) {
        const double a = .17883277, b = 1 - 4 * a;
        return signal <= .5 ? signal * signal / 3 : (Math.Exp((signal - (.5 - a * Math.Log(4 * a))) / a) + b) / 12;
    }

    private double SdrToLinear(double v) => _transfer is 2 or 13
        ? (v <= .04045 ? v / 12.92 : Math.Pow((v + .055) / 1.055, 2.4))
        : (v < .081 ? v / 4.5 : Math.Pow((v + .099) / 1.099, 1 / .45));

    private static byte Srgb(double linear) {
        double v = linear <= .0031308 ? 12.92 * linear : 1.055 * Math.Pow(linear, 1 / 2.4) - .055;
        return (byte)Math.Max(0, Math.Min(255, Math.Floor(v * 255 + .5)));
    }
}
