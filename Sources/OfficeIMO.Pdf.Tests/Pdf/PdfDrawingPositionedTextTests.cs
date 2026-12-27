using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfDrawingPositionedTextTests {
    [Fact]
    public void CanvasDrawingKeepsPreparedGlyphInkAndLogicalTextThroughProfileAliases() {
        const string family = "Prepared Font";
        byte[] retainedData = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphOutlines('A', 'B');
        OfficeTrueTypeFont program = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(retainedData));
        var result = new OfficeTextShapingResult(new[] {
            // Logical A deliberately paints the wider B outline, followed by a second cluster glyph.
            new OfficeShapedGlyph(2, "A", 0, 1000, 100, 200),
            OfficeShapedGlyph.CreatePositionedUnicodeContinuation(1, 0, 0, 0, 200, -100)
        }, OfficeTextDirection.LeftToRight);
        var prepared = new OfficePreparedTextShaping(program, "A", result);
        var drawing = new OfficeDrawing(100D, 80D).AddPositionedText("A", 10D, 20D, 80D, 40D,
            new OfficeFontInfo(family, 20D), OfficeColor.Black, textAdvanceWidth: prepared.Measure(20D));
        drawing.Fonts.Add(family, retainedData);
        drawing.MarkLastTextWithPreparedShaping(prepared);

        // A scoped profile alias would clone with a conflicting program and clear the retained carrier.
        var profileFonts = new OfficeFontFaceCollection().Add(family,
            ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
            new OfficeFontUnicodeRangeSet(new[] { new OfficeFontUnicodeRange('A', 'A') }));
        Assert.NotEqual(family, Assert.Single(profileFonts.Faces).ResourceFamilyName);
        var options = new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(80D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D), Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D) }
            }
        }.RenderingProfile(new OfficeRenderingProfile("prepared-alias", profileFonts));
        byte[] bytes = PdfDocument.Create(options)
            .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(80D))).ToBytes();
        PdfReadDocument loaded = PdfReadDocument.Open(bytes);
        Assert.Equal("A", loaded.ExtractText().Trim());
        Assert.Empty(PdfDocument.Load(bytes).Reader.Images());

        // Independent rectangle geometry proves the selected glyph IDs, offsets, pen advance and continuation.
        // Positioned text uses the alphabetic baseline at frame Y + source font size = 40.
        OfficeShape first = OfficeShape.Rectangle(12D, 14D);
        first.FillColor = OfficeColor.Black;
        first.StrokeColor = null;
        OfficeShape continuation = OfficeShape.Rectangle(8D, 14D);
        continuation.FillColor = OfficeColor.Black;
        continuation.StrokeColor = null;
        var reference = new OfficeDrawing(100D, 80D)
            .AddShape(first, 12D, 22D).AddShape(continuation, 34D, 28D);
        OfficeRasterImage expected = OfficeDrawingRasterRenderer.Render(reference, background: OfficeColor.White);
        OfficeRasterImage actual = OfficeDrawingRasterRenderer.Render(
            loaded.Pages[0].ToDrawing(), background: OfficeColor.White);
        Assert.Equal(OfficeColor.Black, actual.GetPixel(15, 25));
        Assert.Equal(OfficeColor.Black, actual.GetPixel(38, 32));
        Assert.Equal(expected.GetPixels(), actual.GetPixels());
    }

    [Fact]
    public void RightToLeftPreparedGlyphsKeepTheirReadingOrderForEveryReader() {
        const string family = "Prepared Font", text = "\u0645\u0644\u0627";
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 0x0627, 0x0644, 0x0645);
        byte[] bytes = Save(font);

        // Common readers turn right-to-left replacement text around once more, so none may hold several letters.
        string content = System.Text.Encoding.ASCII.GetString(bytes);
        Assert.DoesNotMatch("/ActualText <FEFF06[0-9A-F]{2}06", content);
        Assert.Contains("/ActualText <FEFFFEFB>", content, StringComparison.Ordinal);
        Assert.Equal(text, PdfReadDocument.Open(bytes).ExtractText().Trim());

        // A font with tracking keeps its outlines, because the text commands would lose the distance between the letters.
        byte[] tracked = Save(ManagedTextShapingTestAssets.AddTrackingTable(font,
            ManagedTextShapingTestAssets.CreateTrackingTable(new[] { 10D, 20D }, new[] { 0D }, new[] { new short[] { 100, 100 } })));
        Assert.DoesNotContain("/ActualText <FEFFFEFB>", System.Text.Encoding.ASCII.GetString(tracked), StringComparison.Ordinal);

        static byte[] Save(byte[] data) {
            OfficeTrueTypeFont program = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(data));
            // The first glyph joins the last two letters, which the font does not say.
            var prepared = new OfficePreparedTextShaping(program, text, new OfficeTextShapingResult(new[] {
                new OfficeShapedGlyph(1, "\u0644\u0627", 1), new OfficeShapedGlyph(4, "\u0645", 0)
            }, OfficeTextDirection.RightToLeft));
            var drawing = new OfficeDrawing(100D, 80D).AddPositionedText(text, 10D, 20D, 80D, 40D,
                new OfficeFontInfo(family, 20D), OfficeColor.Black, textAdvanceWidth: prepared.Measure(20D));
            drawing.Fonts.Add(family, data);
            drawing.MarkLastTextWithPreparedShaping(prepared);

            return PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }
                .EmbedStandardFont(PdfStandardFont.Helvetica, data, family)).Drawing(drawing).ToBytes();
        }
    }

    [Fact]
    public void SinglePositionedLineKeepsItsExplicitAdvance() {
        var drawing = new OfficeDrawing(100, 80).AddPositionedText("A", 10, 10, 80, 60,
            new OfficeFontInfo("Helvetica", 20), alignment: OfficeAlignment.Center, textAdvanceWidth: 50);
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(0), Top = global::OfficeIMO.OfficeLength.Points(0), Right = global::OfficeIMO.OfficeLength.Points(0), Bottom = global::OfficeIMO.OfficeLength.Points(0) }
            }
        }).Compose(c => c.Page(p => p.Content(content => content.Drawing(drawing)))).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var letter = Assert.Single(pdf.GetPage(1).Letters);
        Assert.InRange(letter.Width, 49.99D, 50.01D);
        Assert.InRange(letter.Location.X, 24.99D, 25.01D);
    }

    [Theory]
    [InlineData(OfficeAlignment.Center, "\n")]
    [InlineData(OfficeAlignment.Right, "\r\n")]
    [InlineData(OfficeAlignment.Right, "\r")]
    public void PositionedHardLinesRetainTheirOwnAdvance(OfficeAlignment alignment, string separator) {
        var drawing = new OfficeDrawing(100, 80).AddPositionedText("AAAA" + separator + "A", 10, 10, 80, 60,
            new OfficeFontInfo("Helvetica", 20), alignment: alignment, lineHeight: 25);
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(80)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(0), Top = global::OfficeIMO.OfficeLength.Points(0), Right = global::OfficeIMO.OfficeLength.Points(0), Bottom = global::OfficeIMO.OfficeLength.Points(0) }
            }
        }).Compose(c => c.Page(p => p.Content(content => content.Drawing(drawing)))).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal("AAAAA", string.Concat(letters.Select(letter => letter.Value)));
        Assert.InRange(Math.Abs(letters[0].Width - letters[4].Width), 0, .01D);
        Assert.InRange(letters[0].Width, 13.3D, 13.4D);
        double firstAdvance = letters[0].Width * 4;
        double lastAdvance = letters[4].Width;
        double factor = alignment == OfficeAlignment.Center ? .5D : 1D;
        Assert.InRange(Math.Abs(letters[0].Location.X - (10 + (80 - firstAdvance) * factor)), 0, .01D);
        Assert.InRange(Math.Abs(letters[4].Location.X - (10 + (80 - lastAdvance) * factor)), 0, .01D);
        Assert.InRange(Math.Abs(letters[0].Location.Y - letters[4].Location.Y - 25), 0, .01D);
    }
}
