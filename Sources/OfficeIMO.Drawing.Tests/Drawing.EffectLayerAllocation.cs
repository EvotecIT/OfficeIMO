using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class DrawingEffectLayerAllocationTests {
        [Theory]
        [InlineData(0, OfficeBlendMode.Normal)]
        [InlineData(1, OfficeBlendMode.Multiply)]
        [InlineData(2, OfficeBlendMode.Normal)]
        public void NoninvertibleEffectsDoNotAllocateInvisibleLayers(int kind, OfficeBlendMode blend) {
            OfficeDrawing inner = Solid(1D, 1D);
            OfficeTransform transform = kind == 0 ? OfficeTransform.Scale(0D, 1000D)
                : kind == 1 ? OfficeTransform.Scale(1000D, 0D)
                : new OfficeTransform(1D, 2D, 2D, 4D, 0D, 0D);
            OfficeDrawing drawing = new OfficeDrawing(10D, 10D);
            drawing.AddEffectDrawing(inner, transform, blend, new OfficeDrawingSoftMask(inner));

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 100L });

            Assert.All(image.GetPixels(), value => Assert.Equal((byte)0, value));
        }

        // A page can hold hundreds of small transparent objects on canvases of its own size.
        [Theory]
        [InlineData("shape")]
        [InlineData("clip")]
        [InlineData("rotated clip")]
        [InlineData("image")]
        [InlineData("nested")]
        [InlineData("tiles")]
        [InlineData("mask")]
        [InlineData("backdrop")]
        [InlineData("off the page")]
        public void ALayerCostsOnlyTheAreaItsContentPaints(string kind) {
            const double size = 100D;
            OfficeDrawing Page(bool wholeCanvas) {
                var page = Solid(size, size);
                ((OfficeDrawingShape)page.Elements[0]).Shape.FillColor = OfficeColor.FromRgb(230, 240, 200);
                for (int index = 0; index < 40; index++) {
                    double x = 3.3D + index % 8 * 11.4D, y = 5.7D + index / 8 * 17.2D;
                    var layer = new OfficeDrawing(size, size) { CompositesOverBackdrop = kind == "backdrop" };
                    OfficeShape shape = OfficeShape.Ellipse(8D, 12D);
                    shape.FillColor = OfficeColor.FromRgba(200, (byte)(index * 6), 40, 180);
                    shape.StrokeColor = OfficeColor.Blue;
                    var content = new OfficeDrawing(20D, 20D);
                    content.AddShape(shape, 1D, 1D);
                    if (kind == "clip") layer.AddClippedDrawing(content, x, y, OfficeClipPath.Rectangle(6D, 9D));
                    else if (kind == "rotated clip") layer.AddClippedDrawing(content, x, y, OfficeClipPath.Rectangle(6D, 9D),
                        new OfficeImageFrameTransform(35D, x + 3D, y + 4D));
                    else if (kind == "image") layer.AddImage(OfficeDrawingRasterRenderer.ToPng(content), "image/png", new OfficeImageProjection(new OfficeImagePlacement(x, y, 8D, 9D)));
                    else if (kind == "nested") layer.AddEffectDrawing(content, OfficeTransform.Scale(.4D, .6D).Then(OfficeTransform.Translate(x, y)), .7D);
                    else if (kind == "tiles") layer.AddTilingPattern(content, new OfficeImagePlacement(x, y, 7D, 8D), 5D, 6D);
                    else layer.AddShape(shape, x, y);
                    if (wholeCanvas) layer.AddShape(Transparent(size), 0D, 0D);
                    OfficeDrawing mask = new OfficeDrawing(size, size);
                    mask.AddShape(OfficeShape.Rectangle(size, size), 0D, 0D);
                    ((OfficeDrawingShape)mask.Elements[0]).Shape.FillGradient = new OfficeLinearGradient(0D, 0D, 1D, 0D,
                        new OfficeGradientStop(0D, OfficeColor.Black), new OfficeGradientStop(1D, OfficeColor.White));
                    page.AddEffectDrawing(layer, kind == "off the page" ? OfficeTransform.Translate(index % 2 * 150D, .4D) : OfficeTransform.Identity,
                        index % 2 == 0 ? OfficeBlendMode.Normal : OfficeBlendMode.Multiply,
                        kind == "mask" ? new OfficeDrawingSoftMask(mask, OfficeSoftMaskMode.Luminosity) : null, .8D);
                }
                return page;
            }

            OfficeRasterImage expected = OfficeDrawingRasterRenderer.Render(Page(wholeCanvas: true),
                new OfficeDrawingRasterRenderOptions { Scale = 2D, MaxRasterPixels = 100_000_000L });
            OfficeRasterImage actual = OfficeDrawingRasterRenderer.Render(Page(wholeCanvas: false),
                new OfficeDrawingRasterRenderOptions { Scale = 2D, MaxRasterPixels = 400_000L });

            // Moving content to the origin of a smaller layer may round a blended channel the other way.
            Assert.All(expected.GetPixels().Zip(actual.GetPixels(), static (left, right) => Math.Abs(left - right)), static difference => Assert.InRange(difference, 0, 1));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ALayerKeepsPointsThatLieBeyondTheDeclaredSizeOfTheirShape(bool line) {
            OfficeShape shape = line ? OfficeShape.Line(0D, 0D, 80D, 80D)
                : OfficeShape.Polygon(new OfficePoint(0D, 0D), new OfficePoint(80D, 0D), new OfficePoint(80D, 80D), new OfficePoint(0D, 80D));
            shape.FillColor = shape.StrokeColor = OfficeColor.Black;
            shape.StrokeWidth = 4D;
            shape.Width = shape.Height = 10D;
            var layer = new OfficeDrawing(100D, 100D);
            layer.AddShape(shape, 0D, 0D);

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(new OfficeDrawing(100D, 100D).AddEffectDrawing(layer, OfficeTransform.Identity, .5D));

            Assert.InRange(image.GetPixel(60, 60).A, 126, 129);
        }

        private static OfficeShape Transparent(double size) {
            OfficeShape shape = OfficeShape.Rectangle(size, size);
            shape.FillColor = OfficeColor.Transparent;
            shape.StrokeColor = null;
            shape.StrokeWidth = 0D;
            return shape;
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void NonuniformSvgViewportAllocatesAndSamplesEachAxis(bool vertical) {
            string svg = vertical
                ? "<svg xmlns='http://www.w3.org/2000/svg' width='1' height='1000' viewBox='0 0 1000 1' preserveAspectRatio='none'><rect width='1000' height='1' fill='white'/><rect width='1000' height='.25'/></svg>"
                : "<svg xmlns='http://www.w3.org/2000/svg' width='1000' height='1' viewBox='0 0 1 1000' preserveAspectRatio='none'><rect width='1' height='1000' fill='white'/><rect width='.25' height='1000'/></svg>";
            Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int loss));
            Assert.Equal(0, loss);

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L });

            Assert.Equal(vertical ? 1 : 1000, image.Width);
            Assert.Equal(vertical ? 1000 : 1, image.Height);
            for (int index = 0; index < 1000; index++)
                Assert.Equal(index < 250 ? OfficeColor.Black : OfficeColor.White,
                    image.GetPixel(vertical ? 0 : index, vertical ? index : 0));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RotatedOrReflectedAnisotropicEffectsRetainDestinationFootprint(bool rotate) {
            OfficeTransform transform = OfficeTransform.Scale(1000D, .001D).Then(rotate
                ? OfficeTransform.RotateDegrees(90D).Then(OfficeTransform.Translate(1D, 0D))
                : OfficeTransform.Scale(-1D, 1D).Then(OfficeTransform.Translate(1000D, 0D)));
            OfficeDrawing drawing = new OfficeDrawing(rotate ? 1D : 1000D, rotate ? 1000D : 1D);
            drawing.AddEffectDrawing(Solid(1D, 1000D), transform, OfficeBlendMode.Multiply);

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L });

            for (int index = 0; index < 1000; index++)
                Assert.Equal(OfficeColor.Black, image.GetPixel(rotate ? 0 : index, rotate ? index : 0));
        }

        [Fact]
        public void NestedMaskedAnisotropicEffectSharesActualAllocationBudget() {
            OfficeDrawing mask = Solid(.5D, 1000D);
            OfficeDrawing masked = new OfficeDrawing(1000D, 1D);
            masked.AddEffectDrawing(Solid(1D, 1000D), OfficeTransform.Scale(1000D, .001D), OfficeBlendMode.Normal,
                new OfficeDrawingSoftMask(mask, OfficeSoftMaskMode.Alpha));
            OfficeDrawing drawing = new OfficeDrawing(1000D, 1D);
            drawing.AddEffectDrawing(masked, OfficeTransform.Identity);

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L });

            Assert.Equal(OfficeColor.Black, image.GetPixel(100, 0));
            Assert.Equal(OfficeColor.Transparent, image.GetPixel(900, 0));
            Assert.Throws<OfficeLimitExceededException>(() => OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 3_000L }));
        }

        [Fact]
        public void AnisotropicClippedGradientAndTextRetainTheirOwnersAndCancellation() {
            RecordingShaper shaper = new RecordingShaper();
            OfficeDrawing child = new OfficeDrawing(1D, 1000D) { TextShapingProvider = shaper, TextShapingLanguage = "ar-SA" };
            OfficeShape rectangle = OfficeShape.Rectangle(1D, 1000D);
            rectangle.FillColor = OfficeColor.Red;
            rectangle.FillGradient = new OfficeLinearGradient(0D, 0D, 1D, 0D,
                new OfficeGradientStop(0D, OfficeColor.Red), new OfficeGradientStop(1D, OfficeColor.Blue));
            rectangle.StrokeColor = null;
            child.AddShape(rectangle, 0D, 0D);
            child.AddPositionedText("A", 0D, 0D, 1D, 1000D, new OfficeFontInfo("Arial", 1D), textAdvanceWidth: 1D);
            OfficeDrawing clipped = new OfficeDrawing(1D, 1000D);
            clipped.AddClippedDrawing(child, 0D, 0D, OfficeClipPath.Rectangle(.5D, 1000D));
            OfficeDrawing drawing = new OfficeDrawing(1000D, 1D);
            drawing.AddEffectDrawing(clipped, OfficeTransform.Scale(1000D, .001D));

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L });

            Assert.True(image.GetPixel(100, 0).R > image.GetPixel(100, 0).B);
            Assert.Equal(OfficeColor.Transparent, image.GetPixel(900, 0));
            Assert.True(shaper.Calls > 0);
            using CancellationTokenSource cancelled = new CancellationTokenSource();
            cancelled.Cancel();
            Assert.Throws<OperationCanceledException>(() => OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { CancellationToken = cancelled.Token }));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void AnisotropicImageAndPatternUseActualIntermediateAxes(bool tile) {
            OfficeDrawing inner = new OfficeDrawing(1D, 1000D);
            if (tile) {
                inner.AddTilingPattern(Solid(1D, 1000D), new OfficeImagePlacement(0D, 0D, 1D, 1000D), 1D, 1000D);
            } else {
                byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Black));
                inner.AddImage(png, "image/png", new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, 1D, 1000D)));
            }
            OfficeDrawing drawing = new OfficeDrawing(1000D, 1D);
            drawing.AddEffectDrawing(inner, OfficeTransform.Scale(1000D, .001D));

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L });

            for (int index = 0; index < 1000; index++) Assert.Equal(OfficeColor.Black, image.GetPixel(index, 0));
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void EmbeddedSvgImageAndPatternUseProjectedAxesAndSharedBudget(bool pattern, bool vertical) {
            double width = vertical ? 1000D : 1D, height = vertical ? 1D : 1000D;
            byte[] svg = Encoding.UTF8.GetBytes(
                $"<svg xmlns='http://www.w3.org/2000/svg' width='{width}' height='{height}'><rect width='{width}' height='{height}' fill='black'/></svg>");
            OfficeDrawing inner = new OfficeDrawing(width, height);
            OfficeImagePlacement placement = new OfficeImagePlacement(0D, 0D, width, height);
            if (pattern) inner.AddImagePattern(svg, "image/svg+xml", new OfficeImagePatternLayout(placement, placement));
            else inner.AddImage(svg, "image/svg+xml", new OfficeImageProjection(placement));
            OfficeDrawing drawing = new OfficeDrawing(height, width);
            drawing.AddEffectDrawing(inner, OfficeTransform.Scale(height / width, width / height));

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 2_000L });

            for (int index = 0; index < 1000; index++)
                Assert.Equal(OfficeColor.Black, image.GetPixel(vertical ? 0 : index, vertical ? index : 0));
            Assert.Throws<OfficeLimitExceededException>(() => OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 1_999L }));
        }

        [Fact]
        public void EmbeddedSvgProjectionRetainsRotatedCroppedSourceDensity() {
            byte[] svg = Encoding.UTF8.GetBytes(
                "<svg xmlns='http://www.w3.org/2000/svg' width='2' height='1000'><rect width='1' height='1000' fill='black'/><rect x='1' width='1' height='1000' fill='red'/></svg>");
            OfficeDrawing inner = new OfficeDrawing(1000D, 1D);
            inner.AddImage(svg, "image/svg+xml", new OfficeImageProjection(
                new OfficeImagePlacement(0D, -1000D, 1D, 1000D),
                new OfficeImageSourceCrop(0D, 0D, .5D, 0D),
                rotationDegrees: 90D, rotationCenterX: 0D, rotationCenterY: 0D));
            OfficeDrawing drawing = new OfficeDrawing(1D, 1000D);
            drawing.AddEffectDrawing(inner, OfficeTransform.Scale(.001D, 1000D));

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 3_000L });

            for (int index = 0; index < 1000; index++) Assert.Equal(OfficeColor.Black, image.GetPixel(0, index));
            Assert.Throws<OfficeLimitExceededException>(() => OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 2_999L }));
        }

        [Theory]
        [InlineData(45D)]
        [InlineData(135D)]
        [InlineData(225D)]
        [InlineData(315D)]
        public void OrthogonalUnitEffectRetainsExactPixelCeiling(double rotation) {
            OfficeDrawing drawing = new OfficeDrawing(100D, 100D);
            drawing.AddEffectDrawing(Solid(100D, 100D), OfficeTransform.RotateDegrees(rotation, 50D, 50D));

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L });

            Assert.Equal(OfficeColor.Black, image.GetPixel(50, 50));
            OfficeDrawing magnified = new OfficeDrawing(100D, 100D);
            magnified.AddEffectDrawing(Solid(100D, 100D), OfficeTransform.Scale(1.000001D, 1D)
                .Then(OfficeTransform.RotateDegrees(rotation, 50D, 50D)));
            Assert.Throws<OfficeLimitExceededException>(() => OfficeDrawingRasterRenderer.Render(magnified,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L }));
        }

        [Fact]
        public void AnisotropicTransformedTextAllocatesItsPhysicalFrameAndKeepsShaping() {
            RecordingShaper shaper = new RecordingShaper();
            OfficeDrawing inner = new OfficeDrawing(1D, 1000D) { TextShapingProvider = shaper, TextShapingLanguage = "ar-SA" };
            inner.AddPositionedText("A", 0D, 0D, 1D, 1000D,
                new OfficeImageFrameTransform(0D, .5D, 500D, flipHorizontal: true),
                new OfficeFontInfo("Arial", 1000D), textAdvanceWidth: 1D);
            OfficeDrawing drawing = new OfficeDrawing(1000D, 1D);
            drawing.AddEffectDrawing(inner, OfficeTransform.Scale(1000D, .001D));

            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { MaxRasterPixels = 10_000L });

            Assert.True(shaper.Calls > 0);
            Assert.Contains(image.GetPixels(), value => value != 0);
        }

        [Theory]
        [InlineData(OfficeShapeKind.Rectangle, 1D)]
        [InlineData(OfficeShapeKind.RoundedRectangle, 1D)]
        [InlineData(OfficeShapeKind.Ellipse, 1D)]
        [InlineData(OfficeShapeKind.Rectangle, 1.5D)]
        [InlineData(OfficeShapeKind.RoundedRectangle, 1.5D)]
        [InlineData(OfficeShapeKind.Ellipse, 1.5D)]
        public void SparseFilledEffectsRetainTheirSceneAndPaintWithinThePixelLimit(OfficeShapeKind kind, double scale) {
            var drawing = new OfficeDrawing(512D, 512D);
            foreach (double position in new[] { 64.25D, 160.25D }) {
                var layer = new OfficeDrawing(512D, 512D);
                OfficeShape shape = kind == OfficeShapeKind.Rectangle ? OfficeShape.Rectangle(31.5D, 32.25D)
                    : kind == OfficeShapeKind.Ellipse ? OfficeShape.Ellipse(31.5D, 32.25D)
                    : OfficeShape.RoundedRectangle(31.5D, 32.25D, 8D);
                shape.FillColor = OfficeColor.Red;
                shape.StrokeWidth = 0D;
                layer.AddShape(shape, position, position);
                drawing.AddEffectDrawing(layer, OfficeTransform.Identity, .5D);
            }
            long rootPixels = (long)Math.Ceiling(512D * scale) * (long)Math.Ceiling(512D * scale);
            OfficeColor background = OfficeColor.FromRgb(18, 52, 86);
            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions {
                    Scale = scale, Background = background, MaxRasterPixels = rootPixels + 1L
                });

            Assert.Equal((int)Math.Ceiling(512D * scale), image.Width);
            Assert.Equal(background, image.GetPixel(0, 0));
            Assert.Equal(background, image.GetPixel((int)(300D * scale), (int)(300D * scale)));
            OfficeColor composited = OfficeColor.FromRgb(137, 26, 43);
            Assert.Equal(composited, image.GetPixel((int)(80D * scale), (int)(80D * scale)));
            Assert.Equal(composited, image.GetPixel((int)(176D * scale), (int)(176D * scale)));
            Assert.All(drawing.Elements, element => {
                OfficeDrawingEffectGroup effect = Assert.IsType<OfficeDrawingEffectGroup>(element);
                Assert.Equal(512D, effect.Drawing.Width);
                Assert.Equal(512D, effect.Drawing.Height);
            });
            Assert.Throws<OfficeLimitExceededException>(() => OfficeDrawingRasterRenderer.Render(drawing,
                new OfficeDrawingRasterRenderOptions { Scale = scale, MaxRasterPixels = rootPixels - 1L }));
        }

        private static OfficeDrawing Solid(double width, double height) {
            OfficeDrawing drawing = new OfficeDrawing(width, height);
            OfficeShape rectangle = OfficeShape.Rectangle(width, height);
            rectangle.FillColor = OfficeColor.Black;
            rectangle.StrokeColor = null;
            drawing.AddShape(rectangle, 0D, 0D);
            return drawing;
        }

        private sealed class RecordingShaper : IOfficeTextShapingProvider {
            internal int Calls { get; private set; }
            public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) { Calls++; return null; }
        }
    }
}
