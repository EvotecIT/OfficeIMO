namespace OfficeIMO.Drawing.Binary;

/// <summary>Writes the fill, line and shadow of a shape as OfficeArt properties.</summary>
internal static class OfficeArtPaintWriter {
    internal const uint PatternFill = 1U, TextureFill = 2U, PictureFill = 3U;
    private const uint LinearFill = 4U, ScaledLinearFill = 7U;
    private const uint FillVisible = 0x00100010U, FillHidden = 0x00100000U, FillTurnsWithShape = 0x00200020U, FillKeepsDirection = 0x00200000U;
    private const uint LineVisible = 0x00080008U, LineHidden = 0x00080000U;
    // The names of the dashes and line ends in the order of their numbers.
    private static readonly string[] Dashes = { "solid", "sysDash", "sysDot", "sysDashDot", "sysDashDotDot", "dot", "dash", "lgDash", "dashDot", "lgDashDot", "lgDashDotDot" };
    private static readonly string[] Compounds = { "sng", "dbl", "thickThin", "thinThick", "tri" };
    private static readonly string[] LineEnds = { "none", "triangle", "stealth", "diamond", "oval", "arrow" };
    private static readonly string[] LineEndSizes = { "sm", "med", "lg" };

    internal static uint PackColor(OfficeColor color) => (uint)(color.R | color.G << 8 | color.B << 16);

    internal static uint PackOpacity(byte alpha) => (uint)Math.Round(alpha / 255D * 65536D, MidpointRounding.AwayFromZero);

    internal static void AddNoFill(OfficeArtPropertyTableWriter properties) => properties.Add(0x01BF, FillHidden);

    internal static void AddSolidFill(OfficeArtPropertyTableWriter properties, OfficeColor color) {
        properties.Add(0x0181, PackColor(color));
        if (color.A != byte.MaxValue) properties.Add(0x0182, PackOpacity(color.A));
        properties.Add(0x01BF, FillVisible);
    }

    /// <summary>Adds an image that fills the shape, or repeats over it as a texture.</summary>
    internal static void AddPictureFill(OfficeArtPropertyTableWriter properties, uint fillType, uint storeIndex, double opacity, bool rotatesWithShape) {
        properties.Add(0x0180, fillType);
        if (opacity < 1D) properties.AddFixedPoint(0x0182, Math.Max(0D, opacity));
        properties.AddImage(0x0186, storeIndex);
        properties.Add(0x01BF, FillFlags(rotatesWithShape));
    }

    /// <summary>Adds a pattern fill. White dots of the tile get the first color, and black ones the second.</summary>
    internal static void AddPatternFill(OfficeArtPropertyTableWriter properties, uint storeIndex, OfficeColor foreground, OfficeColor background, bool rotatesWithShape) {
        properties.Add(0x0180, PatternFill);
        properties.Add(0x0181, PackColor(foreground));
        if (foreground.A != byte.MaxValue) properties.Add(0x0182, PackOpacity(foreground.A));
        properties.Add(0x0183, PackColor(background));
        if (background.A != byte.MaxValue) properties.Add(0x0184, PackOpacity(background.A));
        properties.AddImage(0x0186, storeIndex);
        properties.Add(0x01BF, FillFlags(rotatesWithShape));
    }

    /// <summary>
    /// Adds a linear gradient, or returns false when its transparency doesn't run evenly from the first color to the last, which
    /// is all the format can describe.
    /// </summary>
    /// <param name="properties">The table that gets the gradient.</param>
    /// <param name="stops">The colors in the order of their places.</param>
    /// <param name="angleDegrees">The DrawingML angle, clockwise from left to right.</param>
    /// <param name="scaled">Whether the angle is scaled with the shape.</param>
    /// <param name="rotatesWithShape">Whether the gradient turns with the shape.</param>
    internal static bool TryAddLinearGradient(OfficeArtPropertyTableWriter properties, IReadOnlyList<OfficeGradientStop> stops, double angleDegrees,
        bool scaled, bool rotatesWithShape) {
        if (stops.Count is < 2 or > ushort.MaxValue || !TryGetOpacityRamp(stops, out byte first, out byte last)) return false;
        properties.Add(0x0180, scaled ? ScaledLinearFill : LinearFill);
        properties.Add(0x0181, PackColor(stops[0].Color));
        // With a list of colors, the two opacities change places.
        properties.Add(0x0182, PackOpacity(last));
        properties.Add(0x0183, PackColor(stops[stops.Count - 1].Color));
        properties.Add(0x0184, PackOpacity(first));
        properties.AddFixedPoint(0x018B, ToOfficeArtAngle(angleDegrees));
        properties.Add(0x018C, 0U);
        properties.AddData(0x0197, CreateStops(stops));
        properties.Add(0x01BF, FillFlags(rotatesWithShape));
        return true;
    }

    /// <summary>The colors of a gradient and their places, as an array property.</summary>
    internal static byte[] CreateStops(IReadOnlyList<OfficeGradientStop> stops) {
        byte[] table = OfficeArtPropertyTableWriter.CreateArray(stops.Count, 8);
        for (int index = 0; index < stops.Count; index++) {
            OfficeArtPropertyTableWriter.WriteUInt32(table, 6 + index * 8, PackColor(stops[index].Color));
            OfficeArtPropertyTableWriter.WriteUInt32(table, 10 + index * 8, (uint)Math.Round(stops[index].Offset * 65536D, MidpointRounding.AwayFromZero));
        }
        return table;
    }

    /// <summary>The angle of a DrawingML gradient, which OfficeArt measures from the bottom up.</summary>
    internal static double ToOfficeArtAngle(double angleDegrees) {
        double angle = (270D - angleDegrees) % 360D;
        return angle < 0D ? angle + 360D : angle;
    }

    /// <summary>
    /// The DrawingML angle of an OfficeArt gradient. Office turns a negative angle by another half circle, which the
    /// specification does not say; other applications write such angles.
    /// </summary>
    internal static double ToDrawingAngle(double angleDegrees) {
        double angle = ((angleDegrees < 0D ? 90D : 270D) - angleDegrees) % 360D;
        return angle < 0D ? angle + 360D : angle;
    }

    internal static void AddNoLine(OfficeArtPropertyTableWriter properties) => properties.Add(0x01FF, LineHidden);

    /// <summary>Adds a line. The compound type, dash, cap, join and ends are DrawingML names, and null for the default.</summary>
    internal static void AddLine(OfficeArtPropertyTableWriter properties, OfficeColor color, long widthEmus, string? compound, string? dash, string? cap, string? join,
        in OfficeArtLineEnd start, in OfficeArtLineEnd end) {
        properties.Add(0x01C0, PackColor(color));
        if (color.A != byte.MaxValue) properties.Add(0x01C1, PackOpacity(color.A));
        properties.Add(0x01CB, (uint)Math.Max(0L, Math.Min(20116800L, widthEmus)));
        if (Array.IndexOf(Compounds, compound) is > 0 and int lines) properties.Add(0x01CD, (uint)lines);
        if (Array.IndexOf(Dashes, dash) is > 0 and int dashing) properties.Add(0x01CE, (uint)dashing);
        AddLineEnd(properties, start, type: 0x01D0, size: 0x01D2);
        AddLineEnd(properties, end, type: 0x01D1, size: 0x01D4);
        if (join switch { "bevel" => 0, "miter" => 1, "round" => 2, _ => -1 } is >= 0 and int joining) properties.Add(0x01D6, (uint)joining);
        if (cap switch { "rnd" => 0, "sq" => 1, "flat" => 2, _ => -1 } is >= 0 and int ending) properties.Add(0x01D7, (uint)ending);
        properties.Add(0x01FF, LineVisible);
    }

    /// <summary>The number of a dash name, or null for one the format doesn't have.</summary>
    internal static uint? DashNumber(string? name) => NumberOf(Dashes, name);

    internal static uint? LineEndNumber(string? name) => NumberOf(LineEnds, name);

    internal static uint? LineEndSizeNumber(string? name) => NumberOf(LineEndSizes, name);

    private static uint? NumberOf(string[] names, string? name) => Array.IndexOf(names, name) is >= 0 and int number ? (uint)number : null;

    internal static string? DashName(uint? dashing) => dashing is uint value && value < Dashes.Length ? Dashes[value] : null;

    /// <summary>The number of a compound line name, or null for one the format doesn't have.</summary>
    internal static uint? CompoundNumber(string? name) => NumberOf(Compounds, name);

    /// <summary>The name of a compound line, or null for a number the format doesn't define.</summary>
    internal static string? CompoundName(uint? style) => style is uint value && value < Compounds.Length ? Compounds[value] : null;

    internal static string? LineEndName(uint? type) => type is uint value && value < LineEnds.Length ? LineEnds[value] : null;

    internal static string? LineEndSizeName(uint? size) => size is uint value && value < LineEndSizes.Length ? LineEndSizes[value] : null;

    /// <summary>Adds a shadow of the shape's own size, moved by an offset and softened by a blur.</summary>
    internal static void AddShadow(OfficeArtPropertyTableWriter properties, OfficeColor color, double offsetXEmus, double offsetYEmus, double blurEmus) {
        properties.Add(0x0200, 0U);
        properties.Add(0x0201, PackColor(color));
        properties.Add(0x0204, PackOpacity(color.A));
        properties.Add(0x0205, (int)Math.Max(int.MinValue, Math.Min(int.MaxValue, Math.Round(offsetXEmus))));
        properties.Add(0x0206, (int)Math.Max(int.MinValue, Math.Min(int.MaxValue, Math.Round(offsetYEmus))));
        properties.Add(0x021C, (uint)Math.Max(0D, Math.Min(int.MaxValue, blurEmus)));
        properties.Add(0x023F, 0x00020002U);
    }

    private static void AddLineEnd(OfficeArtPropertyTableWriter properties, in OfficeArtLineEnd lineEnd, ushort type, ushort size) {
        if (Array.IndexOf(LineEnds, lineEnd.Type) is not (> 0 and int kind)) return;
        properties.Add(type, (uint)kind);
        if (Array.IndexOf(LineEndSizes, lineEnd.Width) is >= 0 and int width) properties.Add(size, (uint)width);
        if (Array.IndexOf(LineEndSizes, lineEnd.Length) is >= 0 and int length) properties.Add((ushort)(size + 1), (uint)length);
    }

    private static uint FillFlags(bool rotatesWithShape) => FillVisible | (rotatesWithShape ? FillTurnsWithShape : FillKeepsDirection);

    /// <summary>
    /// The opacity at the two ends of a gradient, or false when the opacity of its colors doesn't run evenly between them, which
    /// is all the format can describe.
    /// </summary>
    internal static bool TryGetOpacityRamp(IReadOnlyList<OfficeGradientStop> stops, out byte first, out byte last) {
        OfficeGradientStop start = stops[0], end = stops[stops.Count - 1];
        first = last = start.Color.A;
        if (stops.All(stop => stop.Color.A == start.Color.A)) return true;
        if (end.Offset <= start.Offset) return false;
        double slope = (end.Color.A - start.Color.A) / (end.Offset - start.Offset);
        double foreground = start.Color.A - slope * start.Offset, background = foreground + slope;
        if (foreground is < -0.5D or > 255.5D || background is < -0.5D or > 255.5D) return false;
        byte from = first = Round(foreground), to = last = Round(background);
        return stops.All(stop => Math.Abs(stop.Color.A - Math.Round(from + (to - from) * stop.Offset, MidpointRounding.ToEven)) <= 1D);

        static byte Round(double value) => (byte)Math.Max(0D, Math.Min(255D, Math.Round(value, MidpointRounding.ToEven)));
    }
}

/// <summary>How a line ends: the DrawingML names of its arrowhead, width and length.</summary>
internal readonly record struct OfficeArtLineEnd(string? Type, string? Width, string? Length);
