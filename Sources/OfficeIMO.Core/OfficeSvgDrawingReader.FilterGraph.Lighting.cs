namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>Treats the opacity of the input as a height map and lights it.</summary>
    private static float[] LightFilterPixels(float[] input, SvgFilterNode node, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds box,
        SvgInteractiveBounds region, CancellationToken token) {
        int width = grid.Width, height = grid.Height;
        var output = new float[input.Length];
        double surface = node.Values[0], constant = node.Values[1], shininess = node.Values[2];
        double red = Level(node.Color.R), green = Level(node.Color.G), blue = Level(node.Color.B);
        SvgFilterLight? light = node.Light;
        // Without a light source everything is black, and only the diffuse result is opaque.
        double lx = 0D, ly = 0D, lz = 0D, ax = 0D, ay = 0D, az = 0D, cone = -1D;
        bool distant = light?.Kind == "feDistantLight", spot = light?.Kind == "feSpotLight";
        if (light != null && distant) {
            double azimuth = light.Azimuth * Math.PI / 180D, elevation = light.Elevation * Math.PI / 180D;
            (lx, ly, lz) = (Math.Cos(azimuth) * Math.Cos(elevation), Math.Sin(azimuth) * Math.Cos(elevation), Math.Sin(elevation));
        } else if (light != null) {
            (lx, ly, lz) = Place(light.X, light.Y, light.Z);
            if (spot) {
                (double tx, double ty, double tz) = Place(light.AtX, light.AtY, light.AtZ);
                (ax, ay, az) = (tx - lx, ty - ly, tz - lz);
                Normalize(ref ax, ref ay, ref az);
                if (light.Cone.HasValue) cone = Math.Cos(light.Cone.Value * Math.PI / 180D);
            }
        }

        int firstX = Math.Max(0, (int)Math.Floor(region.Left)), lastX = Math.Min(width, (int)Math.Ceiling(region.Right)) - 1;
        int firstY = Math.Max(0, (int)Math.Floor(region.Top)), lastY = Math.Min(height, (int)Math.Ceiling(region.Bottom)) - 1;
        for (int y = firstY; y <= lastY; y++) {
            token.ThrowIfCancellationRequested();
            for (int x = firstX; x <= lastX; x++) {
                double nx = -surface * Slope(x, y, true), ny = -surface * Slope(x, y, false), nz = 1D;
                Normalize(ref nx, ref ny, ref nz);
                double dx = lx, dy = ly, dz = lz, strength = light == null ? 0D : 1D;
                if (light != null && !distant) {
                    (dx, dy, dz) = (lx - x - 0.5D, ly - y - 0.5D, lz - surface * Alpha(x, y));
                    Normalize(ref dx, ref dy, ref dz);
                    if (spot) {
                        double facing = -(dx * ax + dy * ay + dz * az);
                        // The rim of the cone fades over a narrow band instead of ending in steps.
                        const double Rim = 0.016D;
                        strength = facing <= 0D || facing < cone ? 0D : Math.Pow(facing, light.Exponent);
                        if (cone > 0D && facing < cone + Rim) strength *= Math.Max(0D, (facing - cone) / Rim);
                    }
                }
                double amount;
                if (node.Specular) {
                    double hx = dx, hy = dy, hz = dz + 1D;
                    Normalize(ref hx, ref hy, ref hz);
                    amount = constant * Math.Pow(Math.Max(0D, nx * hx + ny * hy + nz * hz), shininess) * strength;
                } else {
                    amount = constant * Math.Max(0D, nx * dx + ny * dy + nz * dz) * strength;
                }
                int dest = (y * width + x) * 4;
                double r = FilterClamp(amount * red), g = FilterClamp(amount * green), b = FilterClamp(amount * blue);
                output[dest] = (float)r;
                output[dest + 1] = (float)g;
                output[dest + 2] = (float)b;
                output[dest + 3] = node.Specular ? (float)Math.Max(r, Math.Max(g, b)) : 1F;
            }
        }
        return output;

        double Level(byte value) => node.Linear ? FilterSrgbToLinear(value / 255D) : value / 255D;
        double Alpha(int x, int y) => input[(y * width + x) * 4 + 3];

        (double X, double Y, double Z) Place(double x, double y, double z) {
            double depth = (grid.ScaleX + grid.ScaleY) / 2D;
            if (!graph.ObjectPrimitives) return ((x - graph.ViewX) * grid.ScaleX - grid.Left, (y - graph.ViewY) * grid.ScaleY - grid.Top, z * depth);
            double bw = box.Right - box.Left, bh = box.Bottom - box.Top;
            return ((box.Left + x * bw) * grid.ScaleX - grid.Left, (box.Top + y * bh) * grid.ScaleY - grid.Top, z * depth * Math.Sqrt((bw * bw + bh * bh) / 2D));
        }

        // The slope along one axis, averaged over the row or column before and after with half the weight.
        // At the rim of the region only the pixels inside it count.
        double Slope(int x, int y, bool horizontal) {
            double sum = 0D, weights = 0D;
            int position = horizontal ? x : y, first = horizontal ? firstX : firstY, last = horizontal ? lastX : lastY;
            int from = Math.Max(first, position - 1), to = Math.Min(last, position + 1);
            if (to <= from) return 0D;
            for (int side = -1; side <= 1; side++) {
                int across = (horizontal ? y : x) + side;
                if (across < (horizontal ? firstY : firstX) || across > (horizontal ? lastY : lastX)) continue;
                double weight = side == 0 ? 2D : 1D;
                sum += weight * (horizontal ? Alpha(to, across) - Alpha(from, across) : Alpha(across, to) - Alpha(across, from));
                weights += weight;
            }
            return 2D * sum / (weights * (to - from));
        }
    }

    private static void Normalize(ref double x, ref double y, ref double z) {
        double length = Math.Sqrt(x * x + y * y + z * z);
        if (length <= 0D) return;
        x /= length;
        y /= length;
        z /= length;
    }
}
