using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeImageMetadataInspector {
    private const int StandardPngGamma = 45455;
    private const int PngCalibrationUnit = 100000;
    private static readonly int[] StandardPngChromaticities = { 31270, 32900, 64000, 33000, 30000, 60000, 15000, 6000 };

    /// <summary>D50 white in the 16.16 fixed-point numbers of an ICC profile.</summary>
    private static readonly int[] ProfileWhite = { 0xF6D6, 0x10000, 0xD32D };

    /// <summary>
    /// Reads the profile that describes the stored colors: the embedded one, or for a PNG picture without one a profile made from its
    /// gamma and chromaticities.
    /// </summary>
    internal static byte[]? ReadColorProfile(byte[] data, OfficeImageFormat format, int maximumBytes, CancellationToken token, out bool hasProfile, int pageIndex = 0) {
        byte[]? profile = ReadIccProfile(data, format, maximumBytes, token, out hasProfile, pageIndex);
        return hasProfile || format != OfficeImageFormat.Png ? profile : ReadPngCalibration(data, token, out hasProfile);
    }

    /// <summary>
    /// Makes a profile from the gAMA and cHRM chunks. Browsers agree on these rules: an sRGB or cICP chunk takes precedence, chromaticities
    /// alone say nothing, and a gamma within five percent of sRGB means sRGB. The usual chromaticities do not change the last rule here,
    /// because many programs write both chunks for ordinary sRGB pictures.
    /// </summary>
    /// <param name="data">The PNG file.</param>
    /// <param name="token">Cancels reading.</param>
    /// <param name="calibrated">True when the colors differ from sRGB, also when no profile can describe them.</param>
    internal static byte[]? ReadPngCalibration(byte[] data, CancellationToken token, out bool calibrated) {
        calibrated = false;
        const int colorTypeOffset = 25;
        if (data.Length <= colorTypeOffset) return null;
        int gamma = -1;
        int[]? chromaticities = null;
        for (int offset = 8; offset <= data.Length - 12;) {
            token.ThrowIfCancellationRequested();
            int length = ReadBigEndian(data, offset);
            if (length < 0 || length > data.Length - 12 - offset) return null;
            string type = ReadAscii(data, offset + 4, 4);
            if (type is "sRGB" or "cICP" or "iCCP") return null;
            if (type is "IDAT" or "IEND") break;
            if (type == "gAMA" && length == 4) gamma = ReadBigEndian(data, offset + 8);
            else if (type == "cHRM" && length == 32) {
                chromaticities = new int[8];
                for (int index = 0; index < chromaticities.Length; index++) chromaticities[index] = ReadBigEndian(data, offset + 8 + index * 4);
            }
            offset += length + 12;
        }
        if (gamma < 0) return null;
        bool gray = (data[colorTypeOffset] & 2) == 0;
        if (gray || chromaticities != null && IsStandard(chromaticities)) chromaticities = null;
        if (chromaticities == null && Math.Abs(gamma - StandardPngGamma) * 20L <= StandardPngGamma) return null;
        calibrated = true;
        double exponent = (double)PngCalibrationUnit / Math.Max(1, gamma);
        if (exponent < .1 || exponent > 10) return null;
        int[]? columns = gray ? Array.Empty<int>() : GetProfileColumns(chromaticities ?? StandardPngChromaticities);
        return columns == null ? null : CreateCalibratedProfile(exponent, columns);
    }

    /// <summary>Allows for the rounding of writers that keep the chromaticities as single-precision numbers.</summary>
    private static bool IsStandard(int[] chromaticities) {
        for (int index = 0; index < chromaticities.Length; index++)
            if (Math.Abs((long)chromaticities[index] - StandardPngChromaticities[index]) > 100) return false;
        return true;
    }

    /// <summary>Returns the XYZ columns of red, green and blue, adapted to D50 with the Bradford transform. Null for unusable primaries.</summary>
    private static int[]? GetProfileColumns(int[] chromaticities) {
        double[] cone = { .8951, .2664, -.1614, -.7502, 1.7135, .0367, .0389, -.0685, 1.0296 };
        var white = new double[3];
        var primaries = new double[9];
        for (int point = 0; point < 4; point++) {
            double x = (double)chromaticities[point * 2] / PngCalibrationUnit, y = (double)chromaticities[point * 2 + 1] / PngCalibrationUnit;
            if (point == 0) {
                if (y <= 0) return null;
                white[0] = x / y; white[1] = 1; white[2] = (1 - x - y) / y;
            } else {
                primaries[point - 1] = x; primaries[point + 2] = y; primaries[point + 5] = 1 - x - y;
            }
        }
        double[]? inverse = Invert(primaries), coneInverse = Invert(cone);
        if (inverse == null || coneInverse == null) return null;
        double[] scale = Multiply(inverse, white), from = Multiply(cone, white);
        double[] to = Multiply(cone, new[] { ProfileWhite[0] / 65536D, 1D, ProfileWhite[2] / 65536D });
        var columns = new int[9];
        for (int primary = 0; primary < 3; primary++) {
            double[] response = Multiply(cone, new[] { primaries[primary] * scale[primary], primaries[primary + 3] * scale[primary], primaries[primary + 6] * scale[primary] });
            for (int axis = 0; axis < 3; axis++) {
                if (from[axis] <= 0) return null;
                response[axis] *= to[axis] / from[axis];
            }
            double[] adapted = Multiply(coneInverse, response);
            for (int axis = 0; axis < 3; axis++) {
                // The last column takes the rest, so that equal channels stay exactly neutral.
                if (primary == 2) columns[6 + axis] = ProfileWhite[axis] - columns[axis] - columns[3 + axis];
                else if (Math.Abs(adapted[axis]) < 16) columns[primary * 3 + axis] = (int)Math.Round(adapted[axis] * 65536);
                else return null;
            }
        }
        return columns;
    }

    private static double[] Multiply(double[] m, double[] v) => new[] {
        m[0] * v[0] + m[1] * v[1] + m[2] * v[2], m[3] * v[0] + m[4] * v[1] + m[5] * v[2], m[6] * v[0] + m[7] * v[1] + m[8] * v[2]
    };

    private static double[]? Invert(double[] m) {
        double a = m[4] * m[8] - m[5] * m[7], b = m[5] * m[6] - m[3] * m[8], c = m[3] * m[7] - m[4] * m[6];
        double determinant = m[0] * a + m[1] * b + m[2] * c;
        if (Math.Abs(determinant) < 1e-6) return null;
        return new[] {
            a / determinant, (m[2] * m[7] - m[1] * m[8]) / determinant, (m[1] * m[5] - m[2] * m[4]) / determinant,
            b / determinant, (m[0] * m[8] - m[2] * m[6]) / determinant, (m[2] * m[3] - m[0] * m[5]) / determinant,
            c / determinant, (m[1] * m[6] - m[0] * m[7]) / determinant, (m[0] * m[4] - m[1] * m[3]) / determinant
        };
    }

    /// <summary>Writes a version 2 display profile with one power curve: gray without columns, RGB with three.</summary>
    private static byte[] CreateCalibratedProfile(double exponent, int[] columns) {
        const int header = 128;
        bool gray = columns.Length == 0;
        var tags = new List<(string Name, byte[] Data)> {
            ("desc", CreateProfileDescription("PNG gamma")), ("cprt", Ascii("text\0\0\0\0No copyright\0")), ("wtpt", CreateXyz(ProfileWhite, 0))
        };
        byte[] curve = Ascii("curv\0\0\0\0\0\0\0\u0001\0\0");
        WriteNumber(curve, 12, (int)Math.Round(exponent * 256), 2);
        if (gray) tags.Add(("kTRC", curve));
        else {
            for (int index = 0; index < 3; index++) tags.Add(("rgb"[index] + "XYZ", CreateXyz(columns, index * 3)));
            for (int index = 0; index < 3; index++) tags.Add(("rgb"[index] + "TRC", curve));
        }
        int length = header + 4 + tags.Count * 12;
        var offsets = new int[tags.Count];
        for (int index = 0; index < tags.Count; index++) {
            // The three curves are one element.
            if (index > 0 && ReferenceEquals(tags[index].Data, tags[index - 1].Data)) offsets[index] = offsets[index - 1];
            else {
                offsets[index] = length;
                length += tags[index].Data.Length + 3 & ~3;
            }
        }
        var profile = new byte[length];
        WriteNumber(profile, 0, length);
        profile[8] = 2; profile[9] = 0x10;
        Copy(gray ? "mntrGRAYXYZ " : "mntrRGB XYZ ", 12);
        WriteNumber(profile, 24, 2000, 2); WriteNumber(profile, 26, 1, 2); WriteNumber(profile, 28, 1, 2);
        Copy("acsp", 36);
        for (int axis = 0; axis < 3; axis++) WriteNumber(profile, 68 + axis * 4, ProfileWhite[axis]);
        WriteNumber(profile, header, tags.Count);
        for (int index = 0; index < tags.Count; index++) {
            int entry = header + 4 + index * 12;
            Copy(tags[index].Name, entry);
            WriteNumber(profile, entry + 4, offsets[index]);
            WriteNumber(profile, entry + 8, tags[index].Data.Length);
            Buffer.BlockCopy(tags[index].Data, 0, profile, offsets[index], tags[index].Data.Length);
        }
        return profile;

        void Copy(string text, int offset) => Encoding.ASCII.GetBytes(text, 0, text.Length, profile, offset);
    }

    private static byte[] Ascii(string text) => Encoding.ASCII.GetBytes(text);

    private static byte[] CreateProfileDescription(string text) {
        // An ASCII text, then empty Unicode and Macintosh ones.
        var description = new byte[12 + text.Length + 1 + 8 + 3 + 67];
        Encoding.ASCII.GetBytes("desc", 0, 4, description, 0);
        WriteNumber(description, 8, text.Length + 1);
        Encoding.ASCII.GetBytes(text, 0, text.Length, description, 12);
        return description;
    }

    private static byte[] CreateXyz(int[] values, int start) {
        var data = new byte[20];
        Encoding.ASCII.GetBytes("XYZ ", 0, 4, data, 0);
        for (int axis = 0; axis < 3; axis++) WriteNumber(data, 8 + axis * 4, values[start + axis]);
        return data;
    }

    private static void WriteNumber(byte[] target, int offset, int value, int bytes = 4) {
        for (int index = 0; index < bytes; index++) target[offset + index] = (byte)(value >> (bytes - 1 - index) * 8);
    }
}
