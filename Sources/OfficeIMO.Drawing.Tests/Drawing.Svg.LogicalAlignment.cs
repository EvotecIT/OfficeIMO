using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingSvgLogicalAlignmentTests {
    [Theory]
    [InlineData(OfficeAlignment.Start, 200D)]
    [InlineData(OfficeAlignment.End, 0D)]
    public void RightToLeftTextAnchorsLogicalAlignmentInsideItsBox(OfficeAlignment alignment, double expectedX) {
        OfficeDrawing drawing = new OfficeDrawing(200D, 40D)
            .AddText("שלום", 0D, 0D, 200D, 40D, alignment: alignment);

        string svg = Encoding.UTF8.GetString(drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Match text = Regex.Match(svg, "<text[^>]*\\sx=\"(?<x>[-0-9.]+)\"[^>]*direction=\"rtl\"|<text[^>]*direction=\"rtl\"[^>]*\\sx=\"(?<x>[-0-9.]+)\"");

        Assert.True(text.Success, svg);
        Assert.Equal(expectedX, double.Parse(text.Groups["x"].Value, CultureInfo.InvariantCulture), 3);
    }
}

public sealed class DrawingRasterLogicalAlignmentTests {
    [Theory]
    [InlineData(OfficeAlignment.Start, true)]
    [InlineData(OfficeAlignment.End, false)]
    public void RightToLeftRasterTextAlignsLogicalAlignmentToItsEdge(OfficeAlignment alignment, bool expectRightHalf) {
        OfficeDrawing drawing = new OfficeDrawing(200D, 40D)
            .AddText("שש", 0D, 0D, 200D, 40D, new OfficeFontInfo("Fixture Hebrew", 20D), OfficeColor.Black, alignment, null);
        var options = new OfficeImageExportOptions { BackgroundColor = OfficeColor.White };
        options.Fonts.Add("Fixture Hebrew", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont(0x05E9));

        AssertInkHalf(drawing.ToRasterImage(options), expectRightHalf);
    }

    [Theory]
    [InlineData(OfficeAlignment.Start, true)]
    [InlineData(OfficeAlignment.End, false)]
    public void RightToLeftRichTextParagraphAlignsLogicalAlignmentToItsEdge(OfficeAlignment alignment, bool expectRightHalf) {
        OfficeDrawing drawing = new OfficeDrawing(200D, 40D).AddRichTextParagraphs(new[] {
            new OfficeRichTextParagraph(new[] {
                new OfficeRichTextRun("שש", OfficeLength.Points(15), OfficeColor.Black, fontFamily: "Fixture Hebrew")
            }, alignment)
        }, 0D, 0D, 200D, 40D);
        var options = new OfficeImageExportOptions { BackgroundColor = OfficeColor.White };
        options.Fonts.Add("Fixture Hebrew", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont(0x05E9));

        AssertInkHalf(drawing.ToRasterImage(options), expectRightHalf);
    }

    private static void AssertInkHalf(OfficeRasterImage image, bool expectRightHalf) {
        byte[] pixels = image.GetPixels();
        int left = image.Width, right = -1;
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                int offset = (y * image.Width + x) * 4;
                if (pixels[offset] >= 128 || pixels[offset + 3] == 0) continue;
                left = Math.Min(left, x);
                right = Math.Max(right, x);
            }
        }

        Assert.True(right >= 0, "The text drew no ink.");
        if (expectRightHalf) Assert.True(left > image.Width / 2, "Start text began at x=" + left + ".");
        else Assert.True(right < image.Width / 2, "End text ended at x=" + right + ".");
    }
}
