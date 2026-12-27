using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int NoiseLattice = 256, NoiseChannels = 4;
    // Each octave has half the strength of the one before, so later ones are lost in 8-bit colours.
    private const int MaximumNoiseOctaves = 10;
    // Keeps lattice positions positive.
    private const double NoiseOrigin = 4096D;

    /// <summary>X and Y hold the base frequencies; the values are the octaves, the seed and whether the edges of the step fit together.</summary>
    private static void ReadFilterTurbulence(XElement p, SvgFilterNode node) {
        node.Operation = SvgFilterOperation.Turbulence;
        node.Mode = p.Attribute("type")?.Value.Trim() == "fractalNoise" ? "fractalNoise" : "turbulence";
        (node.X, node.Y) = Pair(p, "baseFrequency", 0D);
        double octaves = Math.Min(MaximumNoiseOctaves, Math.Truncate(Number(p, "numOctaves", 1D)));
        node.Values = new[] { octaves, Math.Truncate(Number(p, "seed", 0D)), p.Attribute("stitchTiles")?.Value.Trim() == "stitch" ? 1D : 0D };
    }

    /// <summary>Gradient noise of the filter specification, evaluated in the user space of the element.</summary>
    private static float[] TurbulenceFilterPixels(SvgFilterNode node, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds region,
        System.Threading.CancellationToken token) {
        int width = grid.Width, height = grid.Height, octaves = (int)node.Values[0];
        var output = new float[checked(width * height * 4)];
        double regionWidth = (region.Right - region.Left) / grid.ScaleX, regionHeight = (region.Bottom - region.Top) / grid.ScaleY;
        if (octaves < 0 || !(regionWidth > 0D) || !(regionHeight > 0D)) return output;
        bool fractal = node.Mode == "fractalNoise", stitch = node.Values[2] != 0D;
        double frequencyX = stitch ? FitNoiseFrequency(node.X, regionWidth) : node.X;
        double frequencyY = stitch ? FitNoiseFrequency(node.Y, regionHeight) : node.Y;
        int periodX = stitch ? (int)Math.Min(1E6D, Math.Round(regionWidth * frequencyX)) : 0;
        int periodY = stitch ? (int)Math.Min(1E6D, Math.Round(regionHeight * frequencyY)) : 0;
        (byte[] lattice, float[] gradients) = CreateNoiseTables(node.Values[1]);
        // Browsers read the noise at the far corner of a picture pixel.
        double cornerX = 0.5D + grid.PictureScale * 0.5D, cornerY = cornerX;
        var sum = new double[NoiseChannels];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            if (y + 1D <= region.Top || y >= region.Bottom) continue;
            double pointY = (y + cornerY + grid.Top) / grid.ScaleY + graph.ViewY;
            for (int x = Math.Max(0, (int)Math.Floor(region.Left)); x < width && x < region.Right; x++) {
                double pointX = (x + cornerX + grid.Left) / grid.ScaleX + graph.ViewX;
                Array.Clear(sum, 0, NoiseChannels);
                double strength = 1D, noiseX = pointX * frequencyX, noiseY = pointY * frequencyY;
                for (int octave = 0; octave < octaves; octave++) {
                    AddNoise(noiseX, noiseY, periodX << octave, periodY << octave, lattice, gradients, strength, !fractal, sum);
                    noiseX *= 2D;
                    noiseY *= 2D;
                    strength /= 2D;
                }
                int offset = (y * width + x) * 4;
                double alpha = FilterClamp(fractal ? (sum[3] + 1D) / 2D : sum[3]);
                output[offset + 3] = (float)alpha;
                for (int channel = 0; channel < 3; channel++) {
                    output[offset + channel] = (float)(FilterClamp(fractal ? (sum[channel] + 1D) / 2D : sum[channel]) * alpha);
                }
            }
        }
        return output;
    }

    /// <summary>The nearest frequency with a whole number of cells in the length, so opposite edges continue each other.</summary>
    private static double FitNoiseFrequency(double frequency, double length) {
        if (frequency <= 0D) return frequency;
        double lower = Math.Floor(length * frequency) / length, upper = Math.Ceiling(length * frequency) / length;
        return lower > 0D && frequency / lower < upper / frequency ? lower : upper;
    }

    /// <summary>Adds one octave: the four corners of the cell pull with their gradients, blended with a smooth curve.</summary>
    private static void AddNoise(double x, double y, int periodX, int periodY, byte[] lattice, float[] gradients, double strength, bool absolute, double[] sum) {
        double cellX = Math.Floor(x + NoiseOrigin), cellY = Math.Floor(y + NoiseOrigin);
        double left = x + NoiseOrigin - cellX, top = y + NoiseOrigin - cellY;
        int x0 = NoiseCell(cellX, periodX), x1 = NoiseCell(cellX + 1D, periodX);
        int y0 = NoiseCell(cellY, periodY), y1 = NoiseCell(cellY + 1D, periodY);
        int row0 = lattice[x0], row1 = lattice[x1];
        int corner00 = lattice[(row0 + y0) & (NoiseLattice - 1)], corner10 = lattice[(row1 + y0) & (NoiseLattice - 1)];
        int corner01 = lattice[(row0 + y1) & (NoiseLattice - 1)], corner11 = lattice[(row1 + y1) & (NoiseLattice - 1)];
        double blendX = left * left * (3D - 2D * left), blendY = top * top * (3D - 2D * top);
        for (int channel = 0; channel < NoiseChannels; channel++) {
            double upper = Pull(corner00, left, top), lower = Pull(corner01, left, top - 1D);
            upper += blendX * (Pull(corner10, left - 1D, top) - upper);
            lower += blendX * (Pull(corner11, left - 1D, top - 1D) - lower);
            double noise = upper + blendY * (lower - upper);
            sum[channel] += (absolute ? Math.Abs(noise) : noise) * strength;

            double Pull(int corner, double dx, double dy) {
                int index = (channel * NoiseLattice + corner) * 2;
                return dx * gradients[index] + dy * gradients[index + 1];
            }
        }
    }

    /// <summary>The lattice column or row of a cell. Cells past the period of a stitched step start over once.</summary>
    private static int NoiseCell(double cell, int period) {
        if (period > 0 && cell >= NoiseOrigin + period) cell -= period;
        return (int)(cell - Math.Floor(cell / NoiseLattice) * NoiseLattice);
    }

    /// <summary>The shuffled lattice and a unit gradient per channel and lattice point, from the generator the specification prescribes.</summary>
    private static (byte[] Lattice, float[] Gradients) CreateNoiseTables(double seed) {
        const long Modulus = int.MaxValue, Multiplier = 16807L;
        long state = (long)seed;
        if (state <= 0L) state = -(state % (Modulus - 1L)) + 1L;
        if (state > Modulus - 1L) state = Modulus - 1L;
        int Next(int range) {
            state = state * Multiplier % Modulus;
            return (int)(state % range);
        }
        var gradients = new float[NoiseChannels * NoiseLattice * 2];
        for (int index = 0; index < gradients.Length; index += 2) {
            double x = (Next(2 * NoiseLattice) - NoiseLattice) / (double)NoiseLattice;
            double y = (Next(2 * NoiseLattice) - NoiseLattice) / (double)NoiseLattice;
            double length = Math.Sqrt(x * x + y * y);
            if (length <= 0D) continue;
            gradients[index] = (float)(x / length);
            gradients[index + 1] = (float)(y / length);
        }
        var lattice = new byte[NoiseLattice];
        for (int index = 0; index < NoiseLattice; index++) lattice[index] = (byte)index;
        for (int index = NoiseLattice - 1; index > 0; index--) {
            int other = Next(NoiseLattice);
            (lattice[index], lattice[other]) = (lattice[other], lattice[index]);
        }
        return (lattice, gradients);
    }
}
