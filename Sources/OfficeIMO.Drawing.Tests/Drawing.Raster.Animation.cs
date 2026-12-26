using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingRasterTests {
    // Pillow 11.3.0 with libwebp 1.5.0: three lossy 8x8 tiles on a transparent 24x16 canvas. Tiles 1 and 2 are cleared after display,
    // tile 3 has a separate alpha plane, and the file plays three times.
    private const string IndependentLossyAnimatedWebp = "UklGRiYBAABXRUJQVlA4WAoAAAASAAAAFwAADwAAQU5JTQYAAAAAAAAAAwBBTk1GSgAAAAAAAAIAAAcAAAcAACgAAANWUDggMgAAANABAJ0BKggACAAAwBIloAJ0ugH4AAOwAP73xF//Rh/DD+GH+MH/9qWftSz9qWf9piAAQU5NRkoAAAAEAAACAAAHAAAHAAB4AAABVlA4IDIAAADUAQCdASoIAAgAAAASJaACdLoB+AADsAD+7c7f/qcfk4/Jx/X2//Fb/it/xW//icQAAEFOTUZWAAAACAAAAgAABwAABwAA+gAAAkFMUEgFAAAAAShgRAQAVlA4IDAAAADQAQCdASoIAAgAAMASJaACdLoB+AADsAD++1Xj/62D+tg/rYP/rYP/5glfkG8LAAA=";

    // Pillow 11.3.0: the second frame has eight colors and marks unchanged pixels with index 8, past the end of its color table.
    private const string TrimmedPaletteGif = "R0lGODlhEAAIAIIAAP///zwAACgAABQAAAAAAAAAAAAAAAAAACH/C05FVFNDQVBFMi4wAwEAAAAh+QQECgAAACwAAAAAEAAIAAAIJwAJDBAQAIDBgwgNCiSYsCGAhQUdIoQoceLAiBUfXsyocCNHihwDAgAh+QQFFAAIACwGAAEABwAGAIL///8AyAAJCWMAAMg8AAAoAAAUAAAAAAAIEQAFIBhIsKDBgwgCIFw4cEBAADs=";

    [Fact]
    public void AnimatedWebpComposesIndependentLossyFramesWithBlendingAndDisposal() {
        byte[] bytes = Convert.FromBase64String(IndependentLossyAnimatedWebp);

        OfficeRasterFrames frames = OfficeRasterFrames.Load(bytes);

        Assert.Equal(3, frames.PlayCount);
        Assert.Equal(new[] { 40D, 120D, 250D }, frames.Select(frame => frame.Duration.TotalMilliseconds));
        OfficeColor[] tiles = { OfficeColor.FromRgb(200, 40, 40), OfficeColor.FromRgb(40, 160, 60), OfficeColor.FromRgba(40, 60, 200, 128) };
        for (int index = 0; index < 3; index++) {
            for (int tile = 0; tile < 3; tile++) {
                OfficeColor actual = frames[index].Image.GetPixel(4 + tile * 8, 8);
                if (tile != index) {
                    Assert.Equal(0, actual.A);
                    continue;
                }
                Assert.Equal(tiles[tile].A, actual.A);
                Assert.InRange(actual.R, tiles[tile].R - 3, tiles[tile].R + 3);
                Assert.InRange(actual.G, tiles[tile].G - 3, tiles[tile].G + 3);
                Assert.InRange(actual.B, tiles[tile].B - 3, tiles[tile].B + 3);
            }
        }
        // Selecting one frame composes the same canvas as loading all of them.
        OfficeRasterImage selected = OfficeRasterImage.Load(bytes, new OfficeRasterDecodeOptions { FrameIndex = 1 });
        Assert.Equal(frames[1].Image.GetPixels(), selected.GetPixels());
        Assert.False(OfficeRasterFrames.TryLoad(bytes, out _, new OfficeRasterDecodeOptions { MaxDecodedPixels = 24 * 16 * 3 - 1 }));
    }

    [Fact]
    public void AnimatedWebpWithADamagedLaterFrameIsRefusedAsASequence() {
        byte[] bytes = Convert.FromBase64String(IndependentLossyAnimatedWebp);
        int last = System.Text.Encoding.GetEncoding("ISO-8859-1").GetString(bytes).LastIndexOf("ALPH", StringComparison.Ordinal);
        bytes[last + 10] ^= 0xFF;
        Assert.False(OfficeRasterFrames.TryLoad(bytes, out OfficeRasterFrames? frames));
        Assert.Null(frames);
        Assert.Throws<InvalidDataException>(() => OfficeRasterFrames.Load(bytes));
    }

    [Fact]
    public void GifFrameMayMarkTransparencyPastItsColorTable() {
        byte[] bytes = Convert.FromBase64String(TrimmedPaletteGif);
        Assert.True(OfficeImageReader.TryValidateContent(bytes, "trimmed.gif", out _));

        OfficeRasterFrames frames = OfficeRasterFrames.Load(bytes);

        Assert.Equal(new[] { 100D, 200D }, frames.Select(frame => frame.Duration.TotalMilliseconds));
        Assert.Equal(OfficeColor.FromRgb(0, 200, 0), frames[1].Image.GetPixel(8, 4));
        Assert.Equal(OfficeColor.FromRgb(9, 9, 99), frames[1].Image.GetPixel(6, 1));
        Assert.Equal(OfficeColor.White, frames[1].Image.GetPixel(9, 4));
        Assert.Equal(OfficeColor.FromRgb(20, 0, 0), frames[1].Image.GetPixel(1, 4));
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Gif, 3)]
    [InlineData(OfficeImageExportFormat.Gif, 0)]
    [InlineData(OfficeImageExportFormat.Gif, 1)]
    [InlineData(OfficeImageExportFormat.Webp, 3)]
    [InlineData(OfficeImageExportFormat.Webp, 0)]
    [InlineData(OfficeImageExportFormat.Webp, 1)]
    public void AnimationKeepsPixelsTimingAndPlayCount(OfficeImageExportFormat format, int playCount) {
        // The marker moves over transparency, so earlier pixels must disappear, and the third frame repeats the second.
        var source = new OfficeRasterFrames(new[] { (3, 40), (17, 120), (17, 30), (9, 1000) }.Select(step => {
            var image = new OfficeRasterImage(31, 13);
            for (int y = 2; y < 9; y++) {
                for (int x = 0; x < 6; x++) image.SetPixel(step.Item1 + x, y, OfficeColor.FromRgb((byte)(x * 40), (byte)(y * 25), 90));
            }
            image.SetPixel(30, 12, OfficeColor.Red);
            return new OfficeRasterFrame(image, TimeSpan.FromMilliseconds(step.Item2));
        }), playCount);

        OfficeRasterFrames decoded = OfficeRasterFrames.Load(source.ToBytes(format));

        Assert.Equal(playCount, decoded.PlayCount);
        Assert.Equal(source.Select(frame => frame.Duration), decoded.Select(frame => frame.Duration));
        for (int index = 0; index < source.Count; index++) Assert.Equal(source[index].Image.GetPixels(), decoded[index].Image.GetPixels());
    }

    [Fact]
    public void RepeatingGifShowsTheFirstFrameAgainWithoutLeftoversFromTheLast() {
        OfficeRasterFrame Marker(int left) {
            var image = new OfficeRasterImage(12, 6);
            for (int y = 1; y < 5; y++) for (int x = 0; x < 3; x++) image.SetPixel(left + x, y, OfficeColor.Red);
            return new OfficeRasterFrame(image, TimeSpan.FromMilliseconds(100));
        }
        var source = new OfficeRasterFrames(new[] { Marker(0), Marker(4), Marker(8) }, playCount: 0);
        byte[] bytes = source.ToBytes(OfficeImageExportFormat.Gif);

        // Play the frame data twice on one canvas, as a viewer does when the animation repeats.
        int frameData = 13 + 3 * (2 << (bytes[10] & 7)) + 19;
        byte[] twice = bytes.Take(bytes.Length - 1).Concat(bytes.Skip(frameData)).ToArray();
        OfficeRasterFrames played = OfficeRasterFrames.Load(twice);

        Assert.Equal(6, played.Count);
        for (int index = 0; index < 6; index++) Assert.Equal(source[index % 3].Image.GetPixels(), played[index].Image.GetPixels());
    }

    [Fact]
    public void LossyWebpRepeatedFrameKeepsTheCompressedPixels() {
        var image = new OfficeRasterImage(32, 32);
        for (int y = 0; y < 32; y++) for (int x = 0; x < 32; x++) image.SetPixel(x, y, OfficeColor.FromRgb((byte)(255 - x * 7), (byte)(x * y), (byte)((x ^ y) * 8)));
        var source = new OfficeRasterFrames(new[] { new OfficeRasterFrame(image, TimeSpan.FromMilliseconds(50)), new OfficeRasterFrame(image, TimeSpan.FromMilliseconds(50)) });
        var options = new OfficeRasterEncodingOptions { Webp = new OfficeWebpEncodeOptions { Mode = OfficeWebpEncodingMode.Lossy, Quality = 30 } };

        OfficeRasterFrames decoded = OfficeRasterFrames.Load(source.ToBytes(OfficeImageExportFormat.Webp, options));

        Assert.NotEqual(image.GetPixel(0, 0), decoded[0].Image.GetPixel(0, 0));
        Assert.Equal(decoded[0].Image.GetPixels(), decoded[1].Image.GetPixels());
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Gif, 1000)]
    [InlineData(OfficeImageExportFormat.Webp, 1000)]
    public void AnimationRoundsFrameTimesWithoutChangingTheTotal(OfficeImageExportFormat format, int total) {
        var source = new OfficeRasterFrames(Enumerable.Range(0, 30).Select(index =>
            new OfficeRasterFrame(new OfficeRasterImage(2, 2, OfficeColor.FromRgb((byte)index, 0, 0)), TimeSpan.FromTicks(TimeSpan.TicksPerSecond / 30))));

        OfficeRasterFrames decoded = OfficeRasterFrames.Load(source.ToBytes(format));

        Assert.Equal(total, decoded.Sum(frame => frame.Duration.TotalMilliseconds));
    }

    [Fact]
    public void GifCountsCraftedCollidingColorsWithBoundedWork() {
        // Each color starts probing at the first slots of the table, so an unbounded search walks past all earlier ones.
        int[] colors = Enumerable.Range(0, 1 << 24).Where(rgb => ((((uint)rgb * 2654435761U) >> 8) & 65535) < 256).Take(32000).ToArray();
        var histogram = new OfficeColorHistogram();

        foreach (int rgb in colors) histogram.Add(rgb);

        Assert.False(histogram.IsExact);
        Assert.Equal(256, histogram.CreatePalette(256, out bool exact, default).Length);
        Assert.False(exact);
    }

    [Theory]
    [InlineData(256, true)]
    [InlineData(16, false)]
    public void GifReducesColorsToTheRequestedPaletteAndKeepsFlatAreasExact(int maxColors, bool dither) {
        var background = OfficeColor.FromRgb(251, 249, 243);
        var image = new OfficeRasterImage(96, 96, background);
        for (int y = 0; y < 48; y++) for (int x = 0; x < 96; x++) image.SetPixel(x, y, OfficeColor.FromRgb((byte)(x * 2), (byte)(y * 5), (byte)(255 - x)));
        var options = new OfficeRasterEncodingOptions { Gif = new OfficeGifEncodeOptions { MaxColors = maxColors, Dither = dither } };

        OfficeRasterImage decoded = OfficeRasterImage.Load(image.ToBytes(OfficeImageExportFormat.Gif, options));

        var colors = new HashSet<OfficeColor>();
        double error = 0D;
        for (int y = 0; y < 96; y++) {
            for (int x = 0; x < 96; x++) {
                OfficeColor actual = decoded.GetPixel(x, y), expected = image.GetPixel(x, y);
                colors.Add(actual);
                error += Math.Abs(actual.R - expected.R) + Math.Abs(actual.G - expected.G) + Math.Abs(actual.B - expected.B);
            }
        }
        Assert.InRange(colors.Count, 2, maxColors);
        Assert.InRange(error / (96 * 96 * 3), 0D, maxColors == 256 ? 4D : 12D);
        Assert.Equal(background, decoded.GetPixel(50, 80));
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Gif)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void AnimationRefusesFramesTheFormatCannotStore(OfficeImageExportFormat format) {
        OfficeRasterFrame first = new OfficeRasterFrame(new OfficeRasterImage(4, 4, OfficeColor.Red));
        Assert.Throws<ArgumentException>(() => new OfficeRasterFrames(new[] { first, new OfficeRasterFrame(new OfficeRasterImage(4, 5)) }).ToBytes(format));
        Assert.Throws<ArgumentException>(() => new OfficeRasterFrames(new[] { first, new OfficeRasterFrame(first.Image, TimeSpan.FromHours(5)) }).ToBytes(format));
        Assert.Throws<ArgumentException>(() => new OfficeRasterFrames(new[] { first, first }, 70000).ToBytes(format));
        Assert.Throws<OfficeLimitExceededException>(() => new OfficeRasterFrames(new[] { first, first }).ToBytes(format, new OfficeRasterEncodingOptions { MaxEncodedBytes = 40 }));
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Gif)]
    [InlineData(OfficeImageExportFormat.Webp)]
    public void AnimationCarriesMetadataWithoutLosingFrames(OfficeImageExportFormat format) {
        byte[] xmp = System.Text.Encoding.UTF8.GetBytes("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"><rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\"/></x:xmpmeta>");
        var source = new OfficeRasterFrames(new[] { OfficeColor.Red, OfficeColor.Lime }.Select(color => new OfficeRasterFrame(new OfficeRasterImage(4, 4, color))));

        byte[] encoded = source.ToBytes(format, new OfficeRasterEncodingOptions { Metadata = new OfficeImageMetadata { XmpProfile = xmp } });

        Assert.Equal(xmp, OfficeImageMetadata.Read(encoded).XmpProfile);
        Assert.Equal(OfficeColor.Lime, OfficeRasterFrames.Load(encoded)[1].Image.GetPixel(2, 2));
    }
}
