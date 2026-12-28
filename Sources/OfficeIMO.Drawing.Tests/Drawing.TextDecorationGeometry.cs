using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class TextDecorationGeometryTests {
    [Theory]
    [InlineData(OfficeTextDecorationStyle.Single, 3D)]
    [InlineData(OfficeTextDecorationStyle.Double, 9D)]
    [InlineData(OfficeTextDecorationStyle.Dashed, 3D)]
    [InlineData(OfficeTextDecorationStyle.Dotted, 3D)]
    [InlineData(OfficeTextDecorationStyle.Wavy, 9D)]
    public void ExplicitVectorBandsKeepBoundsColorAndIndependentPattern(OfficeTextDecorationStyle style, double height) {
        OfficeShape shape = OfficeTextDecorationGeometry.CreateHorizontalBand(97D, 3D, style, OfficeColor.Red);
        Assert.Equal(97D, shape.Width);
        Assert.Equal(height, shape.Height);
        Assert.Equal(OfficeColor.Red, shape.FillColor);
        Assert.Null(shape.StrokeColor);
        Assert.NotEmpty(shape.PathCommands);
        Assert.All(shape.PathCommands, c => {
            Assert.InRange(c.Point.X, 0D, 97D);
            Assert.InRange(c.Point.Y, 0D, height);
            Assert.InRange(c.ControlPoint1.X, 0D, 97D);
            Assert.InRange(c.ControlPoint1.Y, 0D, height);
            Assert.InRange(c.ControlPoint2.X, 0D, 97D);
            Assert.InRange(c.ControlPoint2.Y, 0D, height);
        });
    }

    [Theory]
    [InlineData(OfficeTextDecorationStyle.Double)]
    [InlineData(OfficeTextDecorationStyle.Dashed)]
    [InlineData(OfficeTextDecorationStyle.Dotted)]
    [InlineData(OfficeTextDecorationStyle.Wavy)]
    public void LettersAsAPathKeepTheGapsOfTheirUnderline(OfficeTextDecorationStyle style) {
        var text = new OfficeDrawing(200D, 60D);
        text.AddRichText(new[] { new OfficeRichTextRun("nnnn", OfficeLength.Points(40D), OfficeColor.Black, underlineStyle: style) }, 10D, 0D, 180D, 60D, OfficeAlignment.Left, 50D);
        Assert.True(OfficeDrawingRasterRenderer.TryCreateTextClip(text, default, out OfficeClipPath? outline));
        double left = outline!.Commands.Where(command => command.Kind != OfficePathCommandKind.Close).Min(command => command.Point.X);
        double top = outline.Commands.Where(command => command.Kind != OfficePathCommandKind.Close).Min(command => command.Point.Y);
        OfficeShape shape = OfficeShape.Path(outline.Commands);
        shape.FillColor = OfficeColor.Black;
        shape.FillRule = OfficeFillRule.NonZero;
        shape.StrokeWidth = 0D;

        double painted = Ink(text), drawn = Ink(new OfficeDrawing(200D, 60D).AddShape(shape, left, top));
        Assert.InRange(drawn / painted, 0.97D, 1.03D);

        static double Ink(OfficeDrawing drawing) {
            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions { Scale = 8D, Background = OfficeColor.White });
            double ink = 0D;
            for (int y = 0; y < image.Height; y++) for (int x = 0; x < image.Width; x++) ink += 255 - image.GetPixel(x, y).R;
            return ink;
        }
    }

    [Fact]
    public void DecorationGeometryRejectsUnboundedOrInvalidBands() {
        Assert.Throws<ArgumentOutOfRangeException>(() => OfficeTextDecorationGeometry.CreateHorizontalBand(double.PositiveInfinity, 1D, OfficeTextDecorationStyle.Single, OfficeColor.Red));
        Assert.Throws<ArgumentOutOfRangeException>(() => OfficeTextDecorationGeometry.CreateHorizontalBand(20D, 0D, OfficeTextDecorationStyle.Single, OfficeColor.Red));
        Assert.Throws<ArgumentOutOfRangeException>(() => OfficeTextDecorationGeometry.CreateHorizontalBand(1e9D, 1D, OfficeTextDecorationStyle.Dotted, OfficeColor.Red));
    }
}
