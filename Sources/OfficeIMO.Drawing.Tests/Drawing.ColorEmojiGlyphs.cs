using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed class DrawingColorEmojiGlyphTests {
    // Noto Color Emoji stores PNG glyphs in CBDT/CBLC and Apple Color Emoji in sbix. The fixture PNG is
    // 0.8 em square on the baseline, so a 1000-unit em places it at x 0..800 and y 0..800.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PngGlyphIsReadWithItsFontUnitBox(bool sbix) {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateBitmapColorFont(0x1F600, sbix))!;

        Assert.True(font.TryGetGlyphMetrics(0x1F600, out int glyph, out _));
        Assert.True(font.TryGetBitmapGlyph(glyph, out OfficeBitmapGlyphImage? image));
        Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, image!.Png.Take(4));
        Assert.Equal((0D, 0D, 800D, 800D), (image.Left, image.Bottom, image.Width, image.Height));
        Assert.False(font.IsUnpaintableColorGlyph(glyph));
    }

    // Raster and HTML outline routes receive the PNG as a placed box in their y-down output space.
    [Fact]
    public void ColorContoursPlacePngGlyphOnTheBaseline() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateBitmapColorFont(0x1F600, sbix: false))!;

        Assert.True(font.TryGetColorTextContours("\U0001F600", 10D, 20D, 100D, null, OfficeColor.Black, 10000, default,
            out List<OfficeColorGlyphContours> layers));

        OfficeColorGlyphContours layer = Assert.Single(layers);
        Assert.NotNull(layer.Bitmap);
        double baseline = 20D + 800D / 1000D * 100D;
        Assert.Equal(10D, layer.BitmapLeft, 6);
        Assert.Equal(baseline - 80D, layer.BitmapTop, 6);
        Assert.Equal((80D, 80D), (layer.BitmapWidth, layer.BitmapHeight));
    }

    // Segoe UI Emoji keeps 65,429 entries in one CPAL palette; the reader once rejected every palette over 4,096.
    [Fact]
    public void PaletteLargerThanFourThousandEntriesKeepsItsColorLayers() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateColorFontWithPaletteSize(0x1F600, 5000))!;

        Assert.True(font.HasColorGlyphs);
        Assert.True(font.TryGetColorTextContours("\U0001F600", 0D, 0D, 100D, null, OfficeColor.Black, 10000, default,
            out List<OfficeColorGlyphContours> layers));
        Assert.Equal(new[] { OfficeColor.FromRgba(255, 0, 0, 255), OfficeColor.FromRgba(0, 0, 255, 255) }, layers.Select(layer => layer.Color));
    }

    // A duplicate record shares its target's PNG instead of copying it again.
    [Fact]
    public void SbixDuplicateSharesItsTargetsPng() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSbixVariantFont(ManagedTextShapingTestAssets.SbixVariant.Duplicate))!;
        Assert.True(font.TryGetGlyphMetrics(0x1F601, out int duplicate, out _));
        Assert.True(font.TryGetGlyphMetrics(0x1F600, out int target, out _));

        Assert.True(font.TryGetBitmapGlyph(duplicate, out OfficeBitmapGlyphImage? shared));
        Assert.True(font.TryGetBitmapGlyph(target, out OfficeBitmapGlyphImage? original));

        Assert.Same(original!.Png, shared!.Png);
    }

    // A chain of duplicates resolves from any glyph in it, whichever is asked first.
    [Fact]
    public void SbixDuplicateChainResolvesFromEveryGlyph() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSbixVariantFont(ManagedTextShapingTestAssets.SbixVariant.DuplicateChain))!;
        int Glyph(int scalar) { Assert.True(font.TryGetGlyphMetrics(scalar, out int glyph, out _)); return glyph; }

        Assert.True(font.TryGetBitmapGlyph(Glyph(0x1F602), out OfficeBitmapGlyphImage? last));
        Assert.True(font.TryGetBitmapGlyph(Glyph(0x1F601), out OfficeBitmapGlyphImage? middle));
        Assert.True(font.TryGetBitmapGlyph(Glyph(0x1F600), out OfficeBitmapGlyphImage? first));

        Assert.Same(first!.Png, middle!.Png);
        Assert.Same(first.Png, last!.Png);
    }

    // A duplicate shares its target's PNG but is placed from its own outline's bounding-box origin.
    [Fact]
    public void SbixDuplicateIsPlacedFromItsOwnOutline() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSbixVariantFont(ManagedTextShapingTestAssets.SbixVariant.DuplicateWithOwnOutline))!;
        Assert.True(font.TryGetGlyphMetrics(0x1F600, out int target, out _));
        Assert.True(font.TryGetGlyphMetrics(0x1F601, out int duplicate, out _));

        Assert.True(font.TryGetBitmapGlyph(duplicate, out OfficeBitmapGlyphImage? copy));
        Assert.True(font.TryGetBitmapGlyph(target, out OfficeBitmapGlyphImage? original));

        Assert.Same(original!.Png, copy!.Png);
        Assert.Equal((ManagedTextShapingTestAssets.SbixOutlineOrigin.Left, ManagedTextShapingTestAssets.SbixOutlineOrigin.Bottom),
            ((int)original.Left, (int)original.Bottom));
        Assert.Equal((ManagedTextShapingTestAssets.SbixDuplicateOutlineOrigin.Left, ManagedTextShapingTestAssets.SbixDuplicateOutlineOrigin.Bottom),
            ((int)copy.Left, (int)copy.Bottom));
    }

    // A duplicate resolves within the strike that holds it, so its artwork keeps that strike's size.
    [Fact]
    public void SbixDuplicateResolvesWithinItsOwnStrike() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSbixVariantFont(ManagedTextShapingTestAssets.SbixVariant.DuplicateInSmallerStrike))!;
        Assert.True(font.TryGetGlyphMetrics(0x1F600, out int target, out _));
        Assert.True(font.TryGetGlyphMetrics(0x1F601, out int duplicate, out _));

        Assert.True(font.TryGetBitmapGlyph(target, out OfficeBitmapGlyphImage? large));
        Assert.True(font.TryGetBitmapGlyph(duplicate, out OfficeBitmapGlyphImage? small));

        Assert.Equal(400D, large!.Width);
        Assert.Equal(800D, small!.Width);
    }

    // The raster canvas keeps decoded PNG glyphs within its entry budget, dropping the least recently used.
    [Fact]
    public void RasterCanvasBoundsItsDecodedGlyphImages() {
        int count = OfficeRasterCanvas.MaximumCachedColorGlyphImages + 10;
        var fonts = new OfficeFontFaceCollection().Add("Many emoji", ManagedTextShapingTestAssets.CreateManyGlyphSbixFont(count));
        var canvas = new OfficeRasterCanvas(new OfficeRasterImage(400, 60, OfficeColor.White), null, fonts);

        for (int index = 0; index < count; index++) {
            canvas.DrawText(char.ConvertFromUtf32(0x1F600 + index), 0D, 0D, 400D, 60D, OfficeColor.Black, 20D, fontFamily: "Many emoji");
        }

        Assert.Equal(OfficeRasterCanvas.MaximumCachedColorGlyphImages, canvas.CachedColorGlyphImageCount);
        Assert.InRange(canvas.CachedColorGlyphImageBytes, 1L, OfficeRasterCanvas.MaximumCachedColorGlyphPixelBytes);
    }

    // Strikes need not cover every glyph: a glyph missing from the largest strike comes from the next one.
    [Fact]
    public void SbixGlyphMissingFromTheLargestStrikeComesFromASmallerOne() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSbixVariantFont(ManagedTextShapingTestAssets.SbixVariant.MissingFromLargestStrike))!;
        Assert.True(font.TryGetGlyphMetrics(0x1F600, out int glyph, out _));

        Assert.True(font.TryGetBitmapGlyph(glyph, out OfficeBitmapGlyphImage? image));
        Assert.Equal((800D, 800D), (image!.Width, image.Height));
    }

    // sbix origin offsets are measured from the outline's bounding-box origin when the glyph has an outline.
    [Fact]
    public void SbixBitmapOfAnOutlinedGlyphStartsAtTheOutlineOrigin() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSbixVariantFont(ManagedTextShapingTestAssets.SbixVariant.OutlineOrigin))!;
        Assert.True(font.TryGetGlyphMetrics(0x1F600, out int glyph, out _));

        Assert.True(font.TryGetBitmapGlyph(glyph, out OfficeBitmapGlyphImage? image));
        Assert.Equal((ManagedTextShapingTestAssets.SbixOutlineOrigin.Left, ManagedTextShapingTestAssets.SbixOutlineOrigin.Bottom),
            ((int)image!.Left, (int)image.Bottom));
    }

    // Raster text draws PNG color glyphs, as the HTML and PDF routes do.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RasterCanvasDrawsPngColorGlyphs(bool sbix) {
        var fonts = new OfficeFontFaceCollection().Add("Bitmap emoji", ManagedTextShapingTestAssets.CreateBitmapColorFont(0x1F600, sbix));
        var image = new OfficeRasterImage(300, 150, OfficeColor.White);
        var canvas = new OfficeRasterCanvas(image, null, fonts);

        canvas.DrawText("\U0001F600\U0001F600", 10D, 10D, 280D, 130D, OfficeColor.Black, 60D, fontFamily: "Bitmap emoji");

        int red = 0, left = int.MaxValue, right = -1;
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                OfficeColor color = image.GetPixel(x, y);
                if (color.R <= 200 || color.G >= 60 || color.B >= 60) continue;
                red++; left = Math.Min(left, x); right = Math.Max(right, x);
            }
        }
        Assert.True(red > 0, "The PNG glyphs are drawn.");
        // Two 48 px squares (0.8 em at 60 px) one 30 px advance apart: 78 px wide, their union 3744 px.
        Assert.InRange(red, 3744 * 0.93D, 3744 * 1.07D);
        Assert.InRange(right - left + 1, 76, 80);
    }

    // COLR v1 compositing: a red box of 600 units over, inside, outside or blended with a blue one of 400 units.
    [Theory]
    [InlineData(0, "00000000", "00000000")]
    [InlineData(5, "FF0000FF", "00000000")]
    [InlineData(7, "00000000", "FF0000FF")]
    [InlineData(23, "000000FF", "FF0000FF")]
    [InlineData(9, "FF000080", "00000000", 1D, 0.5D)]
    [InlineData(9, "80007FFF", "00000000", 0.5D)]
    [InlineData(10, "7F0080FF", "FF0000FF", 1D, 0.5D)]
    [InlineData(1, "FF0000FF", "00000000", 1D, 1D, 300)]
    public void CompositeColorGlyphCombinesItsLayers(byte mode, string overlap, string sourceOnly, double sourceAlpha = 1D, double backdropAlpha = 1D, short clipWidth = 0) {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(
            ManagedTextShapingTestAssets.CreateColrV1CompositeFont(0x1F600, mode, sourceAlpha, backdropAlpha, clipWidth))!;
        Assert.True(font.TryGetGlyphMetrics(0x1F600, out int glyph, out _));

        Assert.True(font.TryGetBitmapGlyph(glyph, out OfficeBitmapGlyphImage? image));
        OfficeRasterImage picture = OfficeRasterImageDecoder.Decode(image!.Png)!;
        string At(double x, double y) {
            OfficeColor color = picture.GetPixel((int)((x - image.Left) / image.Width * picture.Width),
                (int)((image.Bottom + image.Height - y) / image.Height * picture.Height));
            return color.A == 0 ? "00000000" : $"{color.R:X2}{color.G:X2}{color.B:X2}{color.A:X2}";
        }

        Assert.Equal((overlap, sourceOnly), (At(200D, 350D), At(500D, 350D)));
        Assert.False(((IOfficeColorFontProgram)font).IsColorGlyphApproximated(glyph));
    }

    [Fact]
    public void AtopModeWithTwoTranslucentLayersIsAnApproximation() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateColrV1CompositeFont(0x1F600, 9, 0.5D, 0.5D))!;

        Assert.True(((IOfficeColorFontProgram)font).IsColorGlyphApproximated(1));
    }

    // The deltas of variable paints are not read, so they are exact only at the default weight.
    [Theory]
    [InlineData(400F, false)]
    [InlineData(700F, true)]
    public void VariableGradientIsAnApproximationAwayFromTheDefaultWeight(float weight, bool approximated) {
        byte[] data = ManagedTextShapingTestAssets.CreateColrV1Font(0x1F600, variable: true);
        OfficeFontVariationModel model = OfficeFontVariationModel.Create(OfficeOpenTypeReader.TryCreate(data)!,
            new Dictionary<string, float> { ["wght"] = weight });
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(data, model, out _)!;

        Assert.True(font.TryGetBitmapGlyph(1, out _));
        Assert.Equal(approximated, ((IOfficeColorFontProgram)font).IsColorGlyphApproximated(1));
    }

    // The period is the 400 units between the outer stops, also when the first period starts at a negative radius.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatingRadialGradientKeepsItsPeriodPastRadiusZero(bool shrinks) {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateColrV1Font('A', repeatsRadially: true, shrinks: shrinks))!;
        Assert.True(font.TryGetGlyphMetrics('A', out int glyph, out _));
        Assert.True(font.TryGetBitmapGlyph(glyph, out OfficeBitmapGlyphImage? image));
        OfficeRasterImage picture = OfficeRasterImageDecoder.Decode(image!.Png)!;
        OfficeColor At(double x, double y) => picture.GetPixel((int)((x - image.Left) / image.Width * picture.Width),
            (int)((image.Bottom + image.Height - y) / image.Height * picture.Height));

        // Radius 150 is 7/8 of the way from red to blue and radius 250 is 1/8 of the way, or the other way around when the radii shrink.
        Assert.InRange((int)At(shrinks ? 249D : 149D, 20D).B, 210, 235);
        Assert.InRange((int)At(shrinks ? 149D : 249D, 20D).B, 20, 45);
    }

    [Fact]
    public void RepeatedGradientEndsAtTheLastRepresentablePeriod() {
        var stops = new[] { new OfficeGradientStop(0D, OfficeColor.Black), new OfficeGradientStop(1D, OfficeColor.White) };

        Assert.NotNull(OfficeGradientSpread.Expand(stops, OfficeGradientSpreadMode.Repeat, int.MaxValue - 3D, int.MaxValue - 1D,
            OfficeGradientColorInterpolation.Srgb, interpolateAlphaSeparately: false, maximumStops: 64));
    }

    // Every level paints the next one twice, so 40 small paints would need 2^40 fills.
    [Fact]
    public void NestedCompositesBeyondTheDrawingLimitHaveNoPicture() {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateNestedColrV1CompositeFont(0x1F600, 40))!;

        Assert.True(((IOfficeColorFontProgram)font).HasColorGlyph(1));
        Assert.False(font.TryGetBitmapGlyph(1, out _));
        Assert.True(font.IsUnpaintableColorGlyph(1));
        Assert.True(font.ContainsUnpaintableColorGlyph("\U0001F600"));
    }

    // Reading an element recurses into its children, and a stack overflow cannot be caught.
    [Fact]
    public void DeeplyNestedSvgGlyphHasNoPicture() {
        const int levels = 100_000;
        string document = "<svg xmlns='http://www.w3.org/2000/svg'><g id='glyph1'>" + string.Concat(Enumerable.Repeat("<g>", levels))
            + "<rect width='800' height='800'/>" + string.Concat(Enumerable.Repeat("</g>", levels)) + "</g></svg>";
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSvgColorFont(0x1F600, document))!;

        Assert.False(font.TryGetBitmapGlyph(1, out _));
    }

    // One sweep gradient becomes hundreds of regions, so fewer of them fit.
    [Theory]
    [InlineData(1, true, true)]
    [InlineData(12, false, true)]
    [InlineData(12, true, false)]
    public void SweepGradientsCountTowardsTheDrawingLimitByTheirRegions(int levels, bool sweeps, bool drawn) {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateNestedColrV1CompositeFont(0x1F600, levels, sweeps))!;

        Assert.Equal(drawn, font.TryGetBitmapGlyph(1, out _));
    }

    // The red to blue gradient spans the em by default, not the 400 units that the glyph covers.
    [Theory]
    [InlineData("<linearGradient id='fill' gradientUnits='userSpaceOnUse'>{0}</linearGradient>")]
    [InlineData("<linearGradient id='base' x2='100%'>{0}</linearGradient><linearGradient id='fill' gradientUnits='userSpaceOnUse' href='#base'/>")]
    [InlineData("<linearGradient id='base' gradientUnits='userSpaceOnUse'>{0}</linearGradient><linearGradient id='fill' x2='100%' href='#base'/>")]
    public void SvgGradientInUserSpaceSpansTheEmByDefault(string gradient) {
        string document = "<svg xmlns='http://www.w3.org/2000/svg'><defs>"
            + string.Format(gradient, "<stop stop-color='#f00'/><stop offset='1' stop-color='#00f'/>")
            + "</defs><rect id='glyph1' y='-400' width='400' height='400' fill='url(#fill)'/></svg>";
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSvgColorFont(0x1F600, document))!;

        Assert.True(font.TryGetBitmapGlyph(1, out OfficeBitmapGlyphImage? image));
        OfficeRasterImage picture = OfficeRasterImageDecoder.Decode(image!.Png)!;
        OfficeColor color = picture.GetPixel((int)((300D - image.Left) / image.Width * picture.Width), picture.Height / 2);
        Assert.InRange(color.R, 0.7D * 255D - 8D, 0.7D * 255D + 8D);
    }

    [Theory]
    [InlineData("<svg xmlns='http://www.w3.org/2000/svg' transform='translate(0 -800)'><rect id='glyph1' width='800' height='800' fill='currentColor'/></svg>", "0000FF80")]
    [InlineData("<svg xmlns='http://www.w3.org/2000/svg'><rect id='glyph1' y='-800' width='800' height='800' fill='context-fill'/></svg>", "0000FF80")]
    [InlineData("<svg xmlns='http://www.w3.org/2000/svg'><rect id='glyph1' y='-800' width='800' height='800' fill='none'/></svg>", null)]
    [InlineData("<svg xmlns='http://www.w3.org/2000/svg'><rect id='glyph1' y='-80%' width='80%' height='80%' fill='context-fill'/></svg>", "0000FF80")]
    public void SvgGlyphKeepsItsTransformAndTheTextColorOrStaysBlank(string document, string? expected) {
        OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(ManagedTextShapingTestAssets.CreateSvgColorFont(0x1F600, document))!;

        Assert.True(font.TryGetBitmapGlyph(1, null, OfficeColor.FromRgba(0, 0, 255, 128), out OfficeBitmapGlyphImage? image));
        if (expected == null) {
            Assert.Empty(image!.Drawing!.Elements);
            return;
        }
        Assert.InRange(image!.Bottom, -30D, 0D);
        OfficeRasterImage picture = OfficeRasterImageDecoder.Decode(image.Png)!;
        OfficeColor color = picture.GetPixel(picture.Width / 2, picture.Height / 2);
        Assert.Equal(expected, $"{color.R:X2}{color.G:X2}{color.B:X2}{color.A:X2}");
    }
}
