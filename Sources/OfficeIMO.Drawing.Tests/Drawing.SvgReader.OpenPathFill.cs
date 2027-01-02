using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class DrawingSvgOpenPathFillTests {
        [Fact]
        public void SvgReaderDefaultsOpenPathFillToBlackAndKeepsItsStrokeOpen() {
            const string path = "<path d='M8 8 H88 V88' stroke='blue' stroke-width='4'/>";

            OfficeRasterImage filled = RenderSvg(path);
            Assert.Equal(OfficeColor.Black, filled.GetPixel(64, 32));
            Assert.Equal(OfficeColor.Blue, filled.GetPixel(87, 48));
            Assert.Equal(OfficeColor.Black, filled.GetPixel(48, 47));

            OfficeRasterImage unfilled = RenderSvg(path.Replace("stroke='blue'", "fill='none' stroke='blue'"));
            Assert.Equal(OfficeColor.White, unfilled.GetPixel(64, 32));
            Assert.Equal(OfficeColor.Blue, unfilled.GetPixel(87, 48));
            Assert.Equal(OfficeColor.White, unfilled.GetPixel(48, 47));
        }

        [Theory]
        [InlineData("nonzero", false)]
        [InlineData("evenodd", true)]
        public void SvgReaderFillsCompoundOpenSubpathsUsingTheAuthoredFillRule(string rule, bool hasHole) {
            string path = "<path d='M8 8 H88 V88 H8 M24 24 H72 V72 H24' fill='red' fill-rule='" + rule + "'/>";

            OfficeRasterImage image = RenderSvg(path);

            Assert.Equal(OfficeColor.Red, image.GetPixel(16, 48));
            Assert.Equal(hasHole ? OfficeColor.White : OfficeColor.Red, image.GetPixel(48, 48));
            Assert.Equal(OfficeColor.White, image.GetPixel(4, 48));
        }

        [Fact]
        public void SvgReaderFillsAnOpenCubicWithTwoEndpointsWithoutStrokingItsClosingChord() {
            OfficeRasterImage image = RenderSvg("<path d='M8 80 C8 8 88 8 88 80' fill='red' stroke='blue' stroke-width='4'/>");

            Assert.Equal(OfficeColor.Red, image.GetPixel(48, 50));
            Assert.Equal(OfficeColor.Red, image.GetPixel(48, 79));
            Assert.Equal(OfficeColor.Blue, image.GetPixel(48, 26));
            Assert.Equal(OfficeColor.White, image.GetPixel(48, 84));
        }

        [Theory]
        [InlineData(OfficeFillRule.EvenOdd, false)]
        [InlineData(OfficeFillRule.EvenOdd, true)]
        [InlineData(OfficeFillRule.NonZero, false)]
        [InlineData(OfficeFillRule.NonZero, true)]
        public void SelfCrossingPolygonIsFilledByItsRuleInRasterAndSvg(OfficeFillRule rule, bool turned) {
            OfficeShape star = OfficeShape.Polygon(new OfficePoint(50, 0), new OfficePoint(80, 90), new OfficePoint(0, 35), new OfficePoint(100, 35), new OfficePoint(20, 90));
            star.FillColor = OfficeColor.Red;
            star.FillRule = rule;
            if (turned) star.Transform = OfficeTransform.RotateDegrees(5D, 50D, 50D);
            OfficeDrawing drawing = new OfficeDrawing(100D, 100D).AddShape(star, 0D, 0D);
            OfficeColor center = rule == OfficeFillRule.NonZero ? OfficeColor.Red : OfficeColor.White;

            OfficeRasterImage raster = drawing.ToRasterImage(new OfficeImageExportOptions { BackgroundColor = OfficeColor.White });
            string svg = OfficeDrawingSvgExporter.ToSvg(drawing);

            Assert.Equal(center, raster.GetPixel(50, 50));
            Assert.Equal(OfficeColor.Red, raster.GetPixel(50, 20));
            Assert.Equal(rule == OfficeFillRule.EvenOdd, svg.Contains("fill-rule=\"evenodd\"", StringComparison.Ordinal));
        }

        private static OfficeRasterImage RenderSvg(string content) {
            string source = "<svg xmlns='http://www.w3.org/2000/svg' width='96' height='96'>" + content + "</svg>";
            Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(source), null, out OfficeDrawing? drawing, out int unsupported));
            Assert.NotNull(drawing);
            Assert.Equal(0, unsupported);
            return OfficeDrawingRasterRenderer.Render(drawing!, 1D, OfficeColor.White);
        }
    }
}
