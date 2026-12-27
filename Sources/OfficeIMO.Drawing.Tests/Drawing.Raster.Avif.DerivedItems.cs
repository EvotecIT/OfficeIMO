using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Pictures put together from several items, turned or cropped, and streams that store header and tiles apart.</summary>
/// <remarks>The fixtures hold drawings coded without loss, so the PNG next to each file is what it has to show.</remarks>
public sealed class DrawingAvifDerivedItemTests {
    [Theory]
    [InlineData("grid-crop-turned", 60, 71)] // Two grids with descriptors in the item data box: color and transparency.
    [InlineData("tile-groups", 128, 128)] // Two tile groups after the frame header, metadata, and data after the codec configuration.
    public void FilesShowTheirDrawing(string name, int width, int height) {
        byte[] bytes = Read(name + ".avif");
        Assert.True(OfficeImageReader.TryIdentify(bytes, null, out OfficeImageInfo info));
        Assert.Equal((OfficeImageFormat.Avif, width, height), (info.Format, info.Width, info.Height));
        Assert.True(OfficeRasterImageDecoder.TryDecode(bytes, out var actual));
        Assert.True(OfficeRasterImageDecoder.TryDecode(Read(name + ".png"), out var expected));
        Assert.Equal((width, height), (actual!.Width, actual.Height));
        Assert.Equal(expected!.GetPixels(), actual.GetPixels());
    }

    [Fact]
    public void TransformsApplyInTheOrderInWhichTheyAreListed() {
        const int width = 5, height = 3;
        var samples = new ushort[8 * 4];
        for (int y = 0; y < height; y++) for (int x = 0; x < width; x++) samples[y * 8 + x] = (ushort)(10 * y + x);
        var frame = new OfficeAv1ReconstructedFrame(width, height, 8, 4, 8, new[] { samples });
        for (int turns = 0; turns < 4; turns++) {
            foreach (string mirror in new[] { "none", "top and bottom", "left and right" }) {
                var presentation = new OfficeAvifPresentation(width, height);
                presentation.Crop(1, 0, 3, 3);
                presentation.Rotate(turns);
                presentation.Crop(0, 1, 3, 2);
                if (mirror != "none") presentation.Mirror(leftAndRight: mirror == "left and right");

                int[][] rows = { new[] { 1, 2, 3 }, new[] { 11, 12, 13 }, new[] { 21, 22, 23 } };
                for (int i = 0; i < turns; i++) // A quarter turn anticlockwise makes the last column the first row.
                    rows = Enumerable.Range(0, 3).Select(row => rows.Select(source => source[2 - row]).ToArray()).ToArray();
                rows = rows.Skip(1).ToArray();
                if (mirror == "top and bottom") rows = Enumerable.Reverse(rows).ToArray();
                if (mirror == "left and right") rows = rows.Select(row => Enumerable.Reverse(row).ToArray()).ToArray();

                OfficeRasterImage image = OfficeAvifColorConverter.Compose(frame, new OfficeAvifColorDescription(1, 13, 1, true), null,
                    new OfficeRasterDecodeOptions(), presentation: presentation);
                Assert.Equal((3, 2), (image.Width, image.Height));
                Assert.Equal(rows.SelectMany(row => row), image.GetPixels().Where((_, i) => i % 4 == 0).Select(value => (int)value));
            }
        }
    }

    [Fact]
    public void ACropToTheWholePictureChangesNothing() {
        var presentation = new OfficeAvifPresentation(4, 3);
        presentation.Crop(0, 0, 4, 3);
        Assert.True(presentation.IsIdentity); // Transparency may carry one next to a turned picture.
    }

    [Fact]
    public void TilesOfSubsampledPicturesMeetBetweenChromaSamples() {
        var picture = Frame(7, 5, 8, 6, (_, _, _) => 0);
        for (int tile = 0; tile < 4; tile++) {
            int left = tile % 2 * 4, top = tile / 2 * 4;
            // Tiles have padding, and those at the right and bottom reach beyond the picture.
            Frame(4, 4, 64, 64, (plane, x, y) => Sample(plane, x + (left >> (plane == 0 ? 0 : 1)), y + (top >> (plane == 0 ? 0 : 1)))).CopyTo(picture, left, top);
        }
        for (int plane = 0; plane < 3; plane++)
            for (int y = 0; y < (plane == 0 ? 5 : 3); y++)
                for (int x = 0; x < (plane == 0 ? 7 : 4); x++)
                    Assert.Equal(Sample(plane, x, y), picture.Value(plane, x, y));

        static ushort Sample(int plane, int x, int y) => (ushort)(100 * plane + 10 * y + x + 1);
        static OfficeAv1ReconstructedFrame Frame(int width, int height, int stride, int rows, Func<int, int, int, ushort> sample) {
            var planes = new ushort[3][];
            for (int plane = 0; plane < 3; plane++) {
                int planeStride = plane == 0 ? stride : stride / 2;
                planes[plane] = new ushort[planeStride * (plane == 0 ? rows : rows / 2)];
                for (int i = 0; i < planes[plane].Length; i++) planes[plane][i] = sample(plane, i % planeStride, i / planeStride);
            }
            return new OfficeAv1ReconstructedFrame(width, height, stride, rows, 8, planes);
        }
    }

    [Theory]
    [InlineData("idat", 6, 2)] // Three rows of tiles, but references to two.
    [InlineData("idat", 8, 64)] // A canvas 16484 pixels wide, which the tiles do not cover.
    [InlineData("dimg", 9, 99)] // A tile that does not exist.
    [InlineData("dimg", 9, 1)] // The grid as its own tile.
    [InlineData("clap", 7, 200)] // A crop wider than the picture.
    [InlineData("clap", 11, 0)] // A denominator of zero.
    [InlineData("irot", 4, 4)] // Only zero to three quarter turns exist.
    public void InconsistentGridsAndTransformsAreRefused(string box, int offset, byte value) {
        byte[] bytes = Read("grid-crop-turned.avif");
        int start = bytes.AsSpan().IndexOf(System.Text.Encoding.ASCII.GetBytes(box));
        Assert.NotEqual(value, bytes[start + offset]);
        bytes[start + offset] = value;
        Assert.False(OfficeRasterImageDecoder.TryDecode(bytes, out _));
    }

    private static byte[] Read(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "Avif", "avif-" + name));
}
