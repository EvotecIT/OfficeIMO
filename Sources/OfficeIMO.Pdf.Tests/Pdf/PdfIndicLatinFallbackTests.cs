using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfIndicLatinFallbackTests {
    [Theory]
    [InlineData(false, 1)]
    [InlineData(false, 0)]
    [InlineData(true, 1)]
    [InlineData(true, 0)]
    public void FallbackKeepsLatinFeatureSettingsAndUnshapedScriptDiagnostic(bool cff, int liga) {
        const string text = "fifi क";
        const string name = "Mixed Latin";
        byte[] data = cff
            ? File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "MixedLatinReview.otf"))
            : ManagedTextShapingTestAssets.CreateMixedLatinLigatureFont(0x0915);
        int successfulProviderRuns = 0;
        var settings = OfficeTextFeatureSettings.Default.With("kern", 0);
        if (liga == 0) settings = settings.With("liga", 0);
        var options = PdfTextShapingOptions.ForRendering(name, PdfTextShapingMode.OpenTypeLigatures,
            featureSettings: settings, providerShapedTextRecorder: (_, _, _, _) => successfulProviderRuns++);
        PdfGlyphRun run = cff ? PdfOpenTypeCffFontProgram.Parse(data, name).ShapeText(text, options)
            : PdfTrueTypeFontProgram.Parse(data, name).ShapeText(text, options);

        Assert.Equal(liga == 0 ? new[] { 2, 3, 2, 3, 1, 4 } : new[] { 5, 5, 1, 4 }, run.Glyphs.Select(glyph => glyph.GlyphId));
        Assert.Equal(liga == 0 ? new[] { 0, 1, 2, 3, 4, 5 } : new[] { 0, 2, 4, 5 }, run.Glyphs.Select(glyph => glyph.LogicalClusterStart));
        Assert.Equal(text, string.Concat(run.Glyphs.Select(glyph => glyph.UnicodeText)));
        Assert.False(run.IsAutomaticallyShaped);
        Assert.Equal(0, successfulProviderRuns);
        Assert.All(run.Glyphs, glyph => Assert.False(glyph.HasPositioning));
        if (cff && liga != 0) {
            var defaultOptions = PdfTextShapingOptions.ForRendering(name, PdfTextShapingMode.OpenTypeLigatures);
            PdfGlyphRun kerned = PdfOpenTypeCffFontProgram.Parse(data, name).ShapeText(text, defaultOptions);
            Assert.Equal(run.TotalAdvanceWidth1000 - 80, kerned.TotalAdvanceWidth1000);
        }
    }
}
