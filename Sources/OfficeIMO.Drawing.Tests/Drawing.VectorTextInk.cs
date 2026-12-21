using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingVectorTextInkTests {
    [Theory]
    [InlineData(0, false)]
    [InlineData(90, true)]
    public void DrawingViewportCropsTextBeforePlacement(double textX, bool cropped) {
        var drawing = Create(textX);
        var results = Inspect(drawing, OfficeTransform.Scale(2, 2).Then(OfficeTransform.Translate(10, 20)));
        var ink = Assert.Single(results);
        Assert.True(ink.Measured && ink.HasInk); Assert.Equal(cropped, ink.Clipped);
        Assert.InRange(ink.Left, 10, 210); Assert.InRange(ink.Right, ink.Left + .01, 210);
        var raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Contains(Enumerable.Range(0, 100).SelectMany(y => Enumerable.Range(0, 100).Select(x => raster.GetPixel(x, y).A)), a => a > 0);
    }

    [Fact]
    public void NestedEffectUsesItsOwnFontAndViewport() {
        var child = Create(90);
        var parent = new OfficeDrawing(200, 200);
        parent.AddEffectDrawing(child, OfficeTransform.Translate(20, 30));
        var ink = Assert.Single(Inspect(parent, OfficeTransform.Identity));
        Assert.True(ink.Measured && ink.Clipped && ink.HasInk);
        Assert.InRange(ink.Left, 110, 120); Assert.Equal(120, ink.Right, 5);
    }

    [Fact]
    public void UnsupportedLayoutIsExplicitAndHiddenGroupsAreSkipped() {
        var child = Create(0);
        var hidden = new OfficeDrawing(100, 100); hidden.AddEffectDrawing(child, OfficeTransform.Identity, opacity: 0);
        Assert.Empty(Inspect(hidden, OfficeTransform.Identity));
        var vertical = new OfficeDrawing(100, 100);
        vertical.AddVerticalText("A", 0, 0, 100, 100);
        var result = Assert.Single(Inspect(vertical, OfficeTransform.Identity));
        Assert.False(result.Measured); Assert.NotNull(result.Reason);
    }

    [Fact]
    public void OuterClipAndGroupContentOffsetAreRespected() {
        var child = Create(0);
        var parent = new OfficeDrawing(200, 200);
        parent.AddClippedDrawing(child, 20, 30, OfficeClipPath.Rectangle(100, 100), 10, 0);
        var canvas = new OfficeRasterCanvas(new OfficeRasterImage(1, 1));
        int count = 0;
        canvas.InspectDrawingTextInk(parent, OfficeTransform.Identity,
            new[] { new OfficeTextInkClip(0, 0, 1, 1, true, true, OfficeTransform.Identity) }, (ink, reason) => {
                count++; Assert.True(ink.IsMeasured && ink.IsClipped); Assert.False(ink.HasInk); Assert.Null(reason);
            });
        Assert.Equal(1, count);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void UnsupportedEffectsOnlyWarnWhenTheyCanContainText(bool text, bool singular) {
        var child = text ? Create(0) : new OfficeDrawing(100, 100);
        if (!text) child.AddShape(OfficeShape.Rectangle(30, 30), 0, 0);
        var parent = new OfficeDrawing(100, 100);
        if (singular) parent.AddEffectDrawing(child, OfficeTransform.Scale(0, 1));
        else parent.AddEffectDrawing(child, OfficeTransform.Identity, OfficeBlendMode.Normal,
            new OfficeDrawingSoftMask(new OfficeDrawing(100, 100)));
        var results = Inspect(parent, OfficeTransform.Identity);
        if (!text) Assert.Empty(results);
        else Assert.False(Assert.Single(results).Measured);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PatternWarningsRetainPotentialText(bool text) {
        var tile = text ? Create(0) : new OfficeDrawing(100, 100);
        if (!text) tile.AddShape(OfficeShape.Rectangle(10, 10), 0, 0);
        var drawing = new OfficeDrawing(200, 200);
        drawing.AddTilingPattern(tile, new OfficeImagePlacement(0, 0, 200, 200), 100, 100);
        var results = Inspect(drawing, OfficeTransform.Identity);
        if (text) Assert.False(Assert.Single(results).Measured);
        else Assert.Empty(results);
    }

    [Fact]
    public void TextInAMaskRemainsExplicitlyUnmeasured() {
        var shape = new OfficeDrawing(100, 100);
        shape.AddShape(OfficeShape.Rectangle(100, 100), 0, 0);
        var parent = new OfficeDrawing(100, 100);
        parent.AddEffectDrawing(shape, OfficeTransform.Identity, OfficeBlendMode.Normal, new OfficeDrawingSoftMask(Create(0)));
        Assert.False(Assert.Single(Inspect(parent, OfficeTransform.Identity)).Measured);
    }

    [Fact]
    public void ShapePresenceTraversalRetainsTheWorkLimit() {
        var child = new OfficeDrawing(100, 100);
        for (int i = 0; i < 4096; i++) child.AddShape(OfficeShape.Rectangle(1, 1), 0, 0);
        var parent = new OfficeDrawing(100, 100);
        parent.AddEffectDrawing(child, OfficeTransform.Identity, OfficeBlendMode.Normal, new OfficeDrawingSoftMask(new OfficeDrawing(100, 100)));
        Assert.Throws<NotSupportedException>(() => Inspect(parent, OfficeTransform.Identity));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LaidOutTextUsesMeasuredGlyphInk(bool rich) {
        var drawing = new OfficeDrawing(100, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A'));
        if (rich) drawing.AddRichText(new[] { new OfficeRichTextRun("A A A", OfficeLength.Points(30), OfficeColor.Black, fontFamily: "Ink") }, 10, 10, 35, 80);
        else drawing.AddText("A A A", 10, 10, 35, 80, font: new OfficeFontInfo("Ink", 30), wrapText: true);
        var results = Inspect(drawing, OfficeTransform.Identity);
        Assert.NotEmpty(results);
        Assert.All(results, ink => Assert.True(ink.Measured));
        Assert.Contains(results, ink => ink.HasInk);
    }

    [Theory]
    [InlineData(false, 0D, false)]
    [InlineData(false, 27D, true)]
    [InlineData(true, 0D, false)]
    [InlineData(true, 27D, true)]
    public void LaidOutInkTracksRenderedPlacement(bool rich, double rotation, bool clipped) {
        var child = new OfficeDrawing(100, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A'));
        if (rich) child.AddRichText(new[] {
            new OfficeRichTextRun("A A", OfficeLength.Points(30), OfficeColor.Black, bold: true, fontFamily: "Ink"),
            new OfficeRichTextRun(" A", OfficeLength.Points(18), OfficeColor.Black, italic: true, fontFamily: "Ink")
        }, 10, 10, 40, 80, rotationDegrees: rotation, verticalAlignment: OfficeTextVerticalAlignment.Center);
        else child.AddText("A A A", 10, 10, 40, 80, font: new OfficeFontInfo("Ink", 30, OfficeFontStyle.Italic),
            wrapText: true, rotationDegrees: rotation, verticalAlignment: OfficeTextVerticalAlignment.Center);
        var drawing = new OfficeDrawing(130, 130);
        drawing.AddClippedDrawing(child, 10, 10, OfficeClipPath.Rectangle(clipped ? 40 : 100, 100));
        var ink = new List<(double Left, double Top, double Right, double Bottom)>();
        bool observedClip = false;
        new OfficeRasterCanvas(new OfficeRasterImage(1, 1)).InspectDrawingTextInk(drawing, OfficeTransform.Identity,
            Array.Empty<OfficeTextInkClip>(), (bounds, reason) => {
                Assert.True(bounds.IsMeasured, reason); observedClip |= bounds.IsClipped;
                if (bounds.HasInk) ink.Add((bounds.Left, bounds.Top, bounds.Right, bounds.Bottom));
            });
        Assert.NotEmpty(ink); Assert.Equal(clipped, observedClip);
        double left = ink.Min(x => x.Left), top = ink.Min(x => x.Top), right = ink.Max(x => x.Right), bottom = ink.Max(x => x.Bottom);
        var raster = OfficeDrawingRasterRenderer.Render(drawing);
        var pixels = Enumerable.Range(0, 130).SelectMany(y => Enumerable.Range(0, 130).Select(x => (X: x, Y: y)))
            .Where(p => raster.GetPixel(p.X, p.Y).A > 0).ToArray();
        Assert.NotEmpty(pixels);
        // Nominal contour geometry and pixel coverage differ by raster sampling.
        Assert.InRange(Math.Abs(pixels.Min(p => p.X) - left), 0, 2);
        Assert.InRange(Math.Abs(pixels.Min(p => p.Y) - top), 0, 2);
        Assert.InRange(Math.Abs(pixels.Max(p => p.X) + 1 - right), 0, 2);
        Assert.InRange(Math.Abs(pixels.Max(p => p.Y) + 1 - bottom), 0, 2);
    }

    [Theory]
    [InlineData(OfficeTextDecorationStyle.Double)]
    [InlineData(OfficeTextDecorationStyle.Wavy)]
    public void LaidOutDecorationEnvelopeContainsRenderedPixels(OfficeTextDecorationStyle decoration) {
        var drawing = new OfficeDrawing(100, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A'));
        drawing.AddRichText(new[] { new OfficeRichTextRun("A A", OfficeLength.Points(30), OfficeColor.Black,
            fontFamily: "Ink", underlineStyle: decoration) }, 20, 10, 40, 80, rotationDegrees: 23);
        var ink = new List<(double Left, double Top, double Right, double Bottom)>();
        new OfficeRasterCanvas(new OfficeRasterImage(1, 1)).InspectDrawingTextInk(drawing, OfficeTransform.Identity,
            Array.Empty<OfficeTextInkClip>(), (bounds, reason) => {
                Assert.True(bounds.IsMeasured, reason);
                if (bounds.HasInk) ink.Add((bounds.Left, bounds.Top, bounds.Right, bounds.Bottom));
            });
        Assert.NotEmpty(ink);
        var raster = OfficeDrawingRasterRenderer.Render(drawing);
        int count = 0;
        for (int y = 0; y < 100; y++) for (int x = 0; x < 100; x++) {
            if (raster.GetPixel(x, y).A == 0) continue;
            count++;
            Assert.Contains(ink, b => x + .5 >= b.Left - 1 && x + .5 <= b.Right + 1 && y + .5 >= b.Top - 1 && y + .5 <= b.Bottom + 1);
        }
        Assert.True(count > 0);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LaidOutInputIsBoundedBeforeLayout(bool rich) {
        var drawing = new OfficeDrawing(100, 100);
        string text = new string('A', 65537);
        if (rich) drawing.AddRichText(new[] { new OfficeRichTextRun(text, OfficeLength.Points(12), OfficeColor.Black) }, 0, 0, 100, 100);
        else drawing.AddText(text, 0, 0, 100, 100, wrapText: true);
        Assert.Throws<NotSupportedException>(() => Inspect(drawing, OfficeTransform.Identity));
    }

    [Theory]
    [InlineData(OfficeAlignment.Left, OfficeFontStyle.Regular, 90D)]
    [InlineData(OfficeAlignment.Center, OfficeFontStyle.Bold, 90D)]
    [InlineData(OfficeAlignment.Right, OfficeFontStyle.Italic, 45D)]
    [InlineData(OfficeAlignment.Right, OfficeFontStyle.Italic | OfficeFontStyle.Underline, 45D)]
    public void HorizontalTextInkMatchesActualPaint(OfficeAlignment alignment, OfficeFontStyle style, double width) {
        var drawing = new OfficeDrawing(120, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A', '.'));
        drawing.AddText("AAAA", 10, 15, width, 60, new OfficeFontInfo("Ink", 25, style), alignment: alignment);
        var ink = new List<(double Left, double Top, double Right, double Bottom)>();
        new OfficeRasterCanvas(new OfficeRasterImage(1, 1)).InspectDrawingTextInk(drawing, OfficeTransform.Identity,
            Array.Empty<OfficeTextInkClip>(), (b, reason) => {
                Assert.True(b.IsMeasured, reason);
                if (b.HasInk) ink.Add((b.Left, b.Top, b.Right, b.Bottom));
            });
        Assert.NotEmpty(ink);
        var raster = OfficeDrawingRasterRenderer.Render(drawing);
        var pixels = Enumerable.Range(0, 100).SelectMany(y => Enumerable.Range(0, 120).Select(x => (X: x, Y: y)))
            .Where(p => raster.GetPixel(p.X, p.Y).A > 0).ToArray();
        Assert.NotEmpty(pixels);
        Assert.InRange(Math.Abs(pixels.Min(p => p.X) - ink.Min(b => b.Left)), 0, 2);
        Assert.InRange(Math.Abs(pixels.Min(p => p.Y) - ink.Min(b => b.Top)), 0, 2);
        Assert.InRange(Math.Abs(pixels.Max(p => p.X) + 1 - ink.Max(b => b.Right)), 0, 2);
        Assert.InRange(Math.Abs(pixels.Max(p => p.Y) + 1 - ink.Max(b => b.Bottom)), 0, 2);
        if (width == 45D && style == OfficeFontStyle.Italic) {
            var ellipsis = new OfficeDrawing(120, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A', '.'));
            ellipsis.AddText("...", 10, 15, width, 60, new OfficeFontInfo("Ink", 25, style), alignment: alignment);
            Assert.Equal(ellipsis.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes, drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes);
        }
    }

    [Fact]
    public void BaselineTextRespectsParentClipping() {
        var child = new OfficeDrawing(100, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A'));
        child.AddText("A", 60, 10, 40, 60, new OfficeFontInfo("Ink", 30));
        var parent = new OfficeDrawing(120, 120);
        parent.AddClippedDrawing(child, 10, 10, OfficeClipPath.Rectangle(70, 100));
        var ink = Assert.Single(Inspect(parent, OfficeTransform.Identity));
        Assert.True(ink.Measured && ink.HasInk && ink.Clipped);
        Assert.Equal(80D, ink.Right, 5);
    }

    [Fact]
    public void BaselineEllipsisOfLongTextStaysWithinWorkLimit() {
        var drawing = new OfficeDrawing(200, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A', '.'));
        drawing.AddText(new string('A', 5000), 0, 0, 100, 80, new OfficeFontInfo("Ink", 30));
        var ink = Assert.Single(Inspect(drawing, OfficeTransform.Identity));
        Assert.True(ink.Measured && ink.HasInk);
        Assert.InRange(ink.Right, ink.Left + .01, 100D);
    }

    private static OfficeDrawing Create(double x) {
        var drawing = new OfficeDrawing(100, 100).AddFont("Ink", ManagedTextShapingTestAssets.CreateFont('A'));
        drawing.AddPositionedTextWithNaturalAdvance("A", x, 20, 10, 40, new OfficeFontInfo("Ink", 30), OfficeColor.Black, 40);
        return drawing;
    }

    private static List<(double Left, double Right, bool HasInk, bool Measured, bool Clipped, string? Reason)> Inspect(OfficeDrawing drawing, OfficeTransform transform) {
        var result = new List<(double, double, bool, bool, bool, string?)>();
        new OfficeRasterCanvas(new OfficeRasterImage(1, 1)).InspectDrawingTextInk(drawing, transform,
            Array.Empty<OfficeTextInkClip>(), (ink, reason) => result.Add((ink.Left, ink.Right, ink.HasInk, ink.IsMeasured, ink.IsClipped, reason)));
        return result;
    }
}
