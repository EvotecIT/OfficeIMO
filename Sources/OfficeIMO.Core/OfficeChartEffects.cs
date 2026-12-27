using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>The shadow and bevel of a chart shape read from a file. Null parts draw nothing.</summary>
internal sealed record OfficeChartEffects(OfficeShadow? Shadow, OfficeChartBevel? Bevel) {
    /// <summary>A shape that stores its own properties without effects, which hides the effects of its series.</summary>
    internal static readonly OfficeChartEffects None = new(null, null);
}

/// <summary>A round bevel along the edges of a shape, in points, under the three-point light of Office. The light is
/// turned clockwise by <paramref name="Turn"/> degrees. A bevel without a width only lights the shape.</summary>
internal sealed record OfficeChartBevel(double Width, double Height, double Turn) {
    // The light was fitted to grey, black and coloured shapes with round bevels exported by PowerPoint. The first number of each
    // light is its strength, the others its direction: to the right, down and towards the viewer.
    private const double AmbientLight = 0.289D, HighlightSharpness = 28.755D;
    private static readonly (double Strength, double X, double Y, double Z)[] Lights = {
        Light(0.318D, 0.978D, 7.767D), Light(0.853D, 0.837D, 4.581D), Light(-0.314D, 1.591D, 5.964D)
    };
    private static readonly (double Strength, double X, double Y, double Z)[] Highlights = {
        Light(0.319D, -0.402D, 1.179D), Light(0.287D, 1.211D, 1.742D), Light(0.302D, 1.225D, 2.302D)
    };

    private static (double, double, double, double) Light(double strength, double tilt, double direction) =>
        (strength, Math.Sin(tilt) * Math.Cos(direction), Math.Sin(tilt) * Math.Sin(direction), Math.Cos(tilt));

    /// <summary>The colour of the flat part of a shape.</summary>
    internal OfficeColor Shade(OfficeColor color) => Lit(color, 0D, 0D, 1D);

    /// <summary>The colour at a distance from an edge whose outward normal is given.</summary>
    internal OfficeColor Shade(OfficeColor color, double normalX, double normalY, double distance) {
        double rest = Math.Max(0D, 1D - Math.Max(distance / Width, 0.01D));
        double slope = Height / Width * rest / Math.Sqrt(1D - rest * rest);
        double up = 1D / Math.Sqrt(1D + slope * slope);
        return Lit(color, normalX * slope * up, normalY * slope * up, up);
    }

    private OfficeColor Lit(OfficeColor color, double x, double y, double z) {
        double turn = Turn * Math.PI / 180D, cos = Math.Cos(turn), sin = Math.Sin(turn);
        (x, y) = (x * cos + y * sin, y * cos - x * sin);
        double colour = AmbientLight, white = 0D;
        foreach ((double strength, double lightX, double lightY, double lightZ) in Lights)
            colour += strength * Math.Max(0D, x * lightX + y * lightY + z * lightZ);
        foreach ((double strength, double lightX, double lightY, double lightZ) in Highlights)
            white += strength * Math.Pow(Math.Max(0D, x * lightX + y * lightY + z * lightZ), HighlightSharpness);
        return OfficeColor.FromRgba(Part(color.R), Part(color.G), Part(color.B), color.A);

        byte Part(byte part) => (byte)Math.Round(Math.Max(0D, Math.Min(255D, part * colour + 255D * white)));
    }
}
