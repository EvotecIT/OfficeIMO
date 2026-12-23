using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingVp8ForwardTransformTests {
    [Fact]
    public void ForwardTransformIsInvertedByTheRfc6386InverseTransform() {
        var source = new byte[16];
        var predicted = new byte[16];
        var coefficients = new int[16];
        uint random = 0x6C8E9CF5U;
        int worst = 0;
        for (int block = 0; block < 20000; block++) {
            for (int index = 0; index < 16; index++) {
                random ^= random << 13; random ^= random >> 17; random ^= random << 5;
                source[index] = (byte)random;
                predicted[index] = (byte)(random >> 8);
            }

            OfficeVp8Encoder.ForwardTransform(source, 0, 4, predicted, 0, 4, coefficients, 0);

            int[] reconstructed = OfficeVp8Transform.InverseTransform4x4(coefficients);
            for (int index = 0; index < 16; index++) {
                worst = Math.Max(worst, Math.Abs(reconstructed[index] - (source[index] - predicted[index])));
            }
        }

        Assert.True(worst <= 1, $"Largest reconstruction error was {worst}.");
    }

    [Fact]
    public void FlatBlockProducesOnlyTheDcCoefficient() {
        byte[] source = Enumerable.Repeat((byte)100, 16).ToArray(), predicted = Enumerable.Repeat((byte)137, 16).ToArray();
        var coefficients = new int[16];

        OfficeVp8Encoder.ForwardTransform(source, 0, 4, predicted, 0, 4, coefficients, 0);

        Assert.Equal(-37 * 8, coefficients[0]);
        Assert.All(coefficients.Skip(1), value => Assert.Equal(0, value));
    }
}
