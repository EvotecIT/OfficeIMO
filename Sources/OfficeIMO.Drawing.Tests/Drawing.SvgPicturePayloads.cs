using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class SvgPicturePayloadTests {
    [Fact]
    public void PicturesKeepTheirBytesAndOrderAndCountTowardsTheOutputLimit() {
        // One small picture between large ones, with sizes that end in each kind of Base64 padding.
        byte[][] pictures = { Picture(70_000, 1), Picture(40, 2), Picture(150_001, 3), Picture(5_003, 4) };
        var drawing = new OfficeDrawing(200D, 200D);
        for (int index = 0; index < pictures.Length; index++) {
            var place = new OfficeImagePlacement(index * 40D, 0D, 30D, 30D);
            if (index == 2) drawing.AddImagePattern(pictures[index], "image/png", new OfficeImagePatternLayout(place, place));
            else drawing.AddImage(pictures[index], "image/png", new OfficeImageProjection(place));
            drawing.AddText("Zażółć " + index, index * 40D, 50D, 40D, 20D);
        }

        string markup = OfficeDrawingSvgExporter.ToSvg(drawing);
        byte[] expected = Encoding.UTF8.GetBytes(markup);

        Assert.Equal(pictures, Regex.Matches(markup, "base64,([^\"]*)\"").Cast<Match>().Select(static match => Convert.FromBase64String(match.Groups[1].Value)));
        Assert.Equal(expected, OfficeDrawingSvgExporter.ToSvgBytes(drawing));
        Assert.Equal(expected, Bounded(expected.Length));
        Assert.Throws<OfficeLimitExceededException>(() => Bounded(expected.Length - 1));

        byte[] Bounded(long limit) => OfficeDrawingSvgExporter.ToSvgBytes(drawing, 1D, OfficeSvgSizeUnit.Point, imageCodec: null,
            resourceIdPrefix: null, maximumUtf8Bytes: limit, cancellationToken: default);
    }

    private static byte[] Picture(int length, int seed) {
        var bytes = new byte[length];
        new Random(seed).NextBytes(bytes);
        new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }.CopyTo(bytes, 0);
        return bytes;
    }
}
