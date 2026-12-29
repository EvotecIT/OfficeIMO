using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void AWideBevelIsLitUpToItsEdge() {
        OfficeShape box = OfficeShape.Rectangle(100D, 100D);
        box.FillColor = OfficeColor.FromRgb(120, 120, 120);
        box.StrokeWidth = 0D;
        OfficeDrawing content = new OfficeDrawing(100D, 100D), target = new(100D, 100D);
        content.AddShape(box, 0D, 0D);
        OfficeDrawingEffects.AddBeveled(target, content, new OfficeBevel("slope", 24D, 24D));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(target, 4D, OfficeColor.White);
        int edge = raster.GetPixel(200, 2).R, slope = raster.GetPixel(200, 5).R, flat = raster.GetPixel(200, 200).R;
        Assert.True(Math.Abs(slope - flat) > 15);
        Assert.InRange(edge, slope - 8, slope + 8);
    }

    [Fact]
    public void ABevelThatIsTurnedLaterIsLitAsItLiesThen() {
        OfficeShape box = OfficeShape.Rectangle(100D, 100D);
        box.FillColor = OfficeColor.FromRgb(120, 120, 120);
        box.StrokeWidth = 0D;
        OfficeDrawing content = new OfficeDrawing(100D, 100D), upright = new(100D, 100D), turned = new(100D, 100D);
        content.AddShape(box, 0D, 0D);
        OfficeDrawingEffects.AddBeveled(upright, content, new OfficeBevel("circle", 24D, 12D));
        OfficeDrawingEffects.AddBeveled(turned, content, new OfficeBevel("circle", 24D, 12D), later: OfficeTransform.RotateDegrees(180D, 50D, 50D));

        OfficeRasterImage first = OfficeDrawingRasterRenderer.Render(upright, 4D, OfficeColor.White), second = OfficeDrawingRasterRenderer.Render(turned, 4D, OfficeColor.White);
        int top = first.GetPixel(200, 24).R, bottom = first.GetPixel(200, 375).R;
        Assert.True(Math.Abs(top - bottom) > 15);
        Assert.InRange(second.GetPixel(200, 375).R, top - 4, top + 4);
        Assert.InRange(second.GetPixel(200, 24).R, bottom - 4, bottom + 4);
    }

    [Theory]
    [InlineData(5D, 0D, 42, true)]
    [InlineData(0D, 0D, 42, false)]
    [InlineData(-5D, 10D, 42, true)]
    [InlineData(-5D, 10D, 47, false)]
    public void ShadowSpreadMovesTheShadowEdge(double spread, double offsetY, int y, bool shadowed) {
        OfficeShape box = OfficeShape.Rectangle(40D, 20D);
        box.FillColor = OfficeColor.White;
        box.StrokeWidth = 0D;
        box.Shadow = new OfficeShadow(OfficeColor.Red, 1D, 0D, offsetY, 0D) { SpreadRadius = spread };
        var drawing = new OfficeDrawing(80D, 80D);
        drawing.AddShape(box, 20D, 20D);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);

        Assert.Equal(shadowed ? OfficeColor.Red : OfficeColor.White, raster.GetPixel(40, y));
    }

    [Fact]
    public void OfficeShadowLayerPlanner_PublishedCallerSignaturePreservesUninsetShadowCore() {
        IReadOnlyList<OfficeShadowLayer> layers = OfficeShadowLayerPlanner.Create(
            opacity: 0.4D,
            blurRadius: 12D,
            baseStrokeWidth: 0D,
            hasFill: true,
            hasStroke: false,
            canExpand: true);

        Assert.True(layers.Count > 1);
        Assert.Contains(layers, layer => layer.Expansion > 0D);
        OfficeShadowLayer core = Assert.Single(layers, layer => layer.Expansion == 0D);
        Assert.True(core.HasFill);
        Assert.False(core.HasStroke);
        Assert.All(layers, layer => Assert.True(layer.Expansion >= 0D));
        double remainingTransparency = 1D;
        foreach (OfficeShadowLayer layer in layers) remainingTransparency *= 1D - layer.Opacity;
        Assert.Equal(0.4D, 1D - remainingTransparency, 6);
    }

    [Fact]
    public void OfficeShadowLayerPlanner_UsesExpandedPrimitiveLayersWithoutOverdarkeningCorners() {
        OfficeShape roundedRectangle = OfficeShape.RoundedRectangle(80D, 30D, 10D);
        IReadOnlyList<OfficeShadowLayer> layers = OfficeShadowLayerPlanner.Create(
            opacity: 0.2D,
            blurRadius: 28D,
            baseStrokeWidth: 0D,
            hasFill: false,
            hasStroke: false,
            canExpand: OfficeShadowLayerPlanner.CanExpand(roundedRectangle),
            minimumShapeDimension: Math.Min(roundedRectangle.Width, roundedRectangle.Height));

        Assert.True(layers.Count > 1);
        Assert.Contains(layers, layer => layer.Expansion > 0D);
        Assert.Contains(layers, layer => layer.Expansion == 0D);
        Assert.Contains(layers, layer => layer.Expansion < 0D);
        Assert.All(layers, layer => {
            Assert.True(layer.HasFill);
            Assert.False(layer.HasStroke);
        });
        Assert.True(layers[layers.Count - 1].Expansion < 0D);
        double compositeOpacity = 1D;
        foreach (OfficeShadowLayer layer in layers) compositeOpacity *= 1D - layer.Opacity;
        Assert.Equal(0.2D, 1D - compositeOpacity, 6);

        OfficeDrawing drawing = new OfficeDrawing(140D, 90D);
        roundedRectangle.FillColor = OfficeColor.White;
        roundedRectangle.StrokeWidth = 0D;
        roundedRectangle.Shadow = new OfficeShadow(OfficeColor.Black, 0.2D, 0D, 8D, 28D);
        drawing.AddShape(roundedRectangle, 30D, 15D);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);

        OfficeColor center = raster.GetPixel(70, 50);
        OfficeColor roundedCorner = raster.GetPixel(30, 50);
        // A 28 pt blur (14 pt deviation) spreads a 30 pt tall shadow, so its middle stays below the 20% core.
        Assert.InRange(center.R, (byte)215, (byte)235);
        Assert.True(roundedCorner.R >= center.R - 20, $"Rounded blur corner {roundedCorner} was materially darker than center {center}.");
    }

    [Fact]
    public void OfficeShadowLayerPlanner_TapersOpaqueBlurInsteadOfPaintingSolidExpandedLayers() {
        OfficeShape rectangle = OfficeShape.Rectangle(80D, 30D);
        IReadOnlyList<OfficeShadowLayer> layers = OfficeShadowLayerPlanner.Create(
            opacity: 1D,
            blurRadius: 12D,
            baseStrokeWidth: 0D,
            hasFill: true,
            hasStroke: false,
            canExpand: OfficeShadowLayerPlanner.CanExpand(rectangle),
            minimumShapeDimension: Math.Min(rectangle.Width, rectangle.Height));

        Assert.True(layers.Count > 1);
        Assert.All(layers.Take(layers.Count - 1), layer => Assert.InRange(layer.Opacity, 0.000001D, 0.999999D));
        Assert.Equal(1D, layers[layers.Count - 1].Opacity);
        Assert.True(layers[0].Opacity < layers[layers.Count - 2].Opacity);

        IReadOnlyList<OfficeShadowLayer> nearOpaqueLayers = OfficeShadowLayerPlanner.Create(
            opacity: 0.999D,
            blurRadius: 12D,
            baseStrokeWidth: 0D,
            hasFill: true,
            hasStroke: false,
            canExpand: true,
            minimumShapeDimension: 30D);
        Assert.Equal(layers.Count, nearOpaqueLayers.Count);
        int firstCoreIndex = Array.FindIndex(layers.ToArray(), layer => layer.Expansion == 0D);
        Assert.True(firstCoreIndex >= 0);
        Assert.InRange(Math.Abs(layers[firstCoreIndex].Opacity - nearOpaqueLayers[firstCoreIndex].Opacity), 0D, 0.01D);

        rectangle.FillColor = OfficeColor.White;
        rectangle.StrokeWidth = 0D;
        rectangle.Shadow = new OfficeShadow(OfficeColor.Black, 1D, 0D, 0D, 12D);
        var drawing = new OfficeDrawing(140D, 80D);
        drawing.AddShape(rectangle, 30D, 25D);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);
        OfficeColor outerBlur = raster.GetPixel(20, 40);
        Assert.InRange(outerBlur.R, (byte)20, (byte)250);
        Assert.Equal(outerBlur.R, outerBlur.G);
        Assert.Equal(outerBlur.G, outerBlur.B);
    }

    [Fact]
    public void OfficeShadowLayerPlanner_ExpandedBlurIncludesPaintedStrokeSilhouette() {
        OfficeShape rectangle = OfficeShape.Rectangle(80D, 30D);

        IReadOnlyList<OfficeShadowLayer> layers = OfficeShadowLayerPlanner.Create(
            opacity: 0.4D,
            blurRadius: 12D,
            baseStrokeWidth: 10D,
            hasFill: true,
            hasStroke: true,
            canExpand: OfficeShadowLayerPlanner.CanExpand(rectangle),
            minimumShapeDimension: Math.Min(rectangle.Width, rectangle.Height));

        Assert.True(layers.Count > 1);
        Assert.Equal(17D, layers[0].Expansion, 6);
        Assert.Contains(layers, layer => Math.Abs(layer.Expansion - 5D) < 0.000001D);
        Assert.True(layers[layers.Count - 1].Expansion < 5D);
        Assert.All(layers, layer => {
            Assert.True(layer.HasFill);
            Assert.False(layer.HasStroke);
        });
    }

    [Fact]
    public void OfficeShadowLayerPlanner_NonExpandableFillPreservesRequestedInteriorOpacity() {
        IReadOnlyList<OfficeShadowLayer> layers = OfficeShadowLayerPlanner.Create(
            opacity: 0.5D,
            blurRadius: 12D,
            baseStrokeWidth: 0D,
            hasFill: true,
            hasStroke: false,
            canExpand: false,
            minimumShapeDimension: 30D);

        OfficeShadowLayer core = Assert.Single(layers, layer => layer.HasFill);
        Assert.False(core.HasStroke);
        Assert.Equal(0.5D, core.Opacity, 6);
        Assert.All(layers.Where(layer => !layer.HasFill), layer => Assert.True(layer.HasStroke));
    }

    [Fact]
    public void BlurredShadow_FollowsPathGeometryOutsideItsDeclaredBox() {
        // The path runs well past its 20 x 20 box; its shadow must not be cut at the box edge.
        OfficeShape path = OfficeShape.Path(20D, 20D,
            OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.LineTo(60D, 0D),
            OfficePathCommand.LineTo(60D, 20D), OfficePathCommand.LineTo(0D, 20D), OfficePathCommand.Close());
        path.FillColor = OfficeColor.White;
        path.StrokeWidth = 0D;
        path.Shadow = new OfficeShadow(OfficeColor.Black, 1D, 0D, 10D, 2D);
        var drawing = new OfficeDrawing(100D, 60D).AddShape(path, 10D, 10D);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);

        Assert.True(raster.GetPixel(55, 36).R < 32, "The shadow under the part of the path beyond its box is missing.");
    }

    [Fact]
    public void BlurredGlow_WithSubpixelRadiusRendersWithoutBlurring() {
        OfficeShape shape = OfficeShape.Rectangle(20D, 10D);
        shape.FillColor = OfficeColor.Blue;
        shape.StrokeWidth = 0D;
        shape.Glow = new OfficeGlow(OfficeColor.FromRgb(255, 0, 255), 1D, 0.01D);
        var drawing = new OfficeDrawing(40D, 30D).AddShape(shape, 10D, 10D);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);

        Assert.Equal(OfficeColor.Blue, raster.GetPixel(20, 15));
        Assert.Equal(OfficeColor.White, raster.GetPixel(5, 15));
    }

    [Fact]
    public void BlurredShadow_KeepsSquareCapCornersOfADiagonalLine() {
        // Square caps on a 45 degree line reach half the width times root two along each axis, beyond the stroke half-width.
        OfficeShape line = OfficeShape.Line(0D, 0D, 100D, 100D);
        line.StrokeColor = OfficeColor.White;
        line.StrokeWidth = 100D;
        line.StrokeLineCap = OfficeStrokeLineCap.Square;
        line.StrokeLineJoin = OfficeStrokeLineJoin.Round;
        line.Shadow = new OfficeShadow(OfficeColor.Black, 1D, 250D, 0D, 1D);
        var drawing = new OfficeDrawing(450D, 260D).AddShape(line, 80D, 80D);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);

        // 62 units left of the shadow's start point lies inside the start cap's corner.
        Assert.True(raster.GetPixel(268, 80).R < 32, "The shadow of the square cap corner was cut off.");
    }

    [Fact]
    public void BlurredShadow_StaysWithinTheRasterBudgetWhenDownscaled() {
        // The 140 x 70 page fits 10000 pixels; the 1008 x 508 effect box must fit them after rounding, not only before it.
        OfficeShape shape = OfficeShape.Rectangle(1000D, 500D);
        shape.FillColor = OfficeColor.Blue;
        shape.StrokeWidth = 0D;
        shape.Shadow = new OfficeShadow(OfficeColor.Black, 1D, 0D, 0D, 2D);
        var drawing = new OfficeDrawing(1000D, 500D).AddShape(shape, 0D, 0D);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            Scale = 0.14D,
            MaxRasterPixels = 10000L
        });

        Assert.Equal(OfficeColor.Blue, raster.GetPixel(70, 35));
    }

    [Fact]
    public void BlurredShadow_OfACrispRectangleDoesNotReplaceANormalRectanglesShadow() {
        OfficeShape crisp = OfficeShape.Rectangle(0.37D, 0.37D);
        crisp.FillColor = OfficeColor.Black;
        crisp.StrokeWidth = 0D;
        crisp.CrispEdges = true;
        crisp.Shadow = new OfficeShadow(OfficeColor.Black, 1D, 0D, 0D, 0.5D);
        OfficeShape normal = crisp.Clone();
        normal.CrispEdges = false;
        OfficeBlurredShapeEffect crispEffect = OfficeBlurredShapeEffect.CreateShadow(crisp)!;
        OfficeBlurredShapeEffect normalEffect = OfficeBlurredShapeEffect.CreateShadow(normal)!;

        byte[] crispCoverage = crispEffect.RenderCoverage(4D, System.Threading.CancellationToken.None, out _, out _);
        byte[] normalCoverage = normalEffect.RenderCoverage(4D, System.Threading.CancellationToken.None, out _, out _);

        Assert.NotEqual(crispCoverage, normalCoverage);
    }

    [Theory]
    [InlineData(4D, 5, true)]
    [InlineData(4D, 6, false)]
    [InlineData(-1D, 2, false)]
    public void SpreadShadow_OfAnOutlineGrowsAndShrinksOnBothSides(double spread, int distance, bool shadowed) {
        OfficeShape box = OfficeShape.Rectangle(40D, 40D);
        box.StrokeColor = OfficeColor.White;
        box.StrokeWidth = 4D;
        box.Shadow = new OfficeShadow(OfficeColor.Red, 1D, 0D, 60D) { SpreadRadius = spread };

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(new OfficeDrawing(80D, 140D).AddShape(box, 20D, 20D), background: OfficeColor.White);

        // The left edge of the shadow's band is centered on x = 20.
        OfficeColor expected = shadowed ? OfficeColor.Red : OfficeColor.White;
        Assert.Equal(expected, raster.GetPixel(20 + distance, 100));
        Assert.Equal(expected, raster.GetPixel(19 - distance, 100));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(20, 100));
    }

    [Fact]
    public void SpreadHalo_GrowsRoundByItsReachAndKeepsTheOpacityOfItsContent() {
        var content = new OfficeDrawing(200D, 100D);
        foreach ((double x, byte alpha) in new[] { (30D, (byte)255), (130D, (byte)128) }) {
            OfficeShape box = OfficeShape.Rectangle(40D, 40D);
            box.FillColor = OfficeColor.FromRgba(0, 0, 255, alpha);
            box.StrokeWidth = 0D;
            content.AddShape(box, x, 30D);
        }
        var target = new OfficeDrawing(200D, 100D);
        OfficeDrawingEffects.AddHalo(target, content, OfficeTransform.Identity, 20D, 0D, OfficeColor.Red, 1D);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(target);

        foreach ((int left, int alpha) in new[] { (30, 255), (130, 128) }) {
            foreach ((int x, int y) in new[] { (20, 20), (-18, 20), (20, -18), (57, 20), (-13, -13), (52, 52) })
                Assert.InRange(raster.GetPixel(left + x, 30 + y).A, alpha - 1, alpha + 1);
            // Twenty units from a corner are fourteen along each side.
            foreach ((int x, int y) in new[] { (-22, 20), (20, -22), (-16, -16), (55, 55) })
                Assert.Equal(0, raster.GetPixel(left + x, 30 + y).A);
        }
    }

    [Fact]
    public void SpreadShadow_OfAShapeWithoutPaintStaysFilled() {
        OfficeShape triangle = OfficeShape.Polygon(new OfficePoint(0D, 0D), new OfficePoint(100D, 0D), new OfficePoint(50D, 100D));
        triangle.StrokeWidth = 0D;
        triangle.Shadow = new OfficeShadow(OfficeColor.Red, 1D, 0D, 0D) { SpreadRadius = 5D };

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(new OfficeDrawing(120D, 120D).AddShape(triangle, 10D, 10D), background: OfficeColor.White);

        Assert.Equal(OfficeColor.Red, raster.GetPixel(60, 40));
    }

    [Fact]
    public void BlurredGlow_OfAnElongatedEllipseFollowsItsOutline() {
        // Near the ends of a 200 x 2 ellipse the outline 10 units out stays about 10 units tall;
        // the ellipse grown along its axes would be only about 6 units tall there.
        OfficeShape ellipse = OfficeShape.Ellipse(200D, 2D);
        ellipse.FillColor = OfficeColor.Blue;
        ellipse.StrokeWidth = 0D;
        ellipse.Glow = new OfficeGlow(OfficeColor.FromRgb(255, 0, 255), 1D, 20D);
        var drawing = new OfficeDrawing(240D, 60D).AddShape(ellipse, 20D, 30D);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);

        OfficeColor halo = raster.GetPixel(210, 22);
        Assert.True(halo.G < 140, $"Expected the glow near the ellipse end, found {halo}.");
    }
}
