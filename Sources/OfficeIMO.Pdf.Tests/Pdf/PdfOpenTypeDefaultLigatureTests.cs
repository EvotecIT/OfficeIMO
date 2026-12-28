using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfOpenTypeDefaultLigatureTests {
    [Theory]
    [InlineData(false, "\u0627\u064E")]
    [InlineData(true, "\u0627\u064E")]
    [InlineData(false, "\u05D0\u05B7")]
    [InlineData(true, "\u05D0\u05B7")]
    public void DiagnosedFallbackRetainsDirectionalMarkClustersWithoutRecordingCoverage(bool explicitManaged, string text) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(2048, 1229,
            0x0627, 0x064E, 0xFE8D, 0x05D0, 0x05B7);
        var font = PdfTrueTypeFontProgram.Parse(data, "Diagnosed cluster");
        IOfficeTextShapingProvider? provider = explicitManaged ? OfficeManagedTextShapingProvider.Instance : null;
        int successes = 0;
        var options = PdfTextShapingOptions.ForRendering("Diagnosed cluster", PdfTextShapingMode.OpenTypeLigatures,
            shapingProvider: provider, providerShapedTextRecorder: (_, _, _, _) => successes++);

        PdfGlyphRun run = font.ShapeText(text, options);

        Assert.True(font.TryGetGlyphId(text[0] == '\u0627' ? 0xFE8D : text[0], out int baseGlyph));
        Assert.True(font.TryGetGlyphId(text[1], out int markGlyph));
        Assert.Equal(new[] { baseGlyph, markGlyph }, run.Glyphs.Select(glyph => glyph.GlyphId));
        Assert.Equal(new[] { 0, 1 }, run.Glyphs.Select(glyph => glyph.TextIndex));
        Assert.Equal(text, string.Concat(run.Glyphs.Select(glyph => glyph.UnicodeText)));
        Assert.Equal(text, run.ActualText);
        Assert.Null(run.SourceShapingResult);
        Assert.False(run.IsAutomaticallyShaped);
        Assert.Equal(0, successes);
        Assert.Equal(14.4D, font.MeasureTextWidth(text, 12D, PdfTextShapingMode.OpenTypeLigatures, provider), 8);
        Assert.Equal(14.40234375D, font.MeasureTextWidth(text, 12D, PdfTextShapingMode.OpenTypeLigatures,
            provider, useFontUnitAdvances: true), 8);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DiagnosedFallbackRetainsJoiningAcrossAnArabicMark(bool explicitManaged) {
        const string text = "\u0628\u064E\u062A";
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x0628, 0x062A, 0x064E, 0xFE91, 0xFE96);
        var font = PdfTrueTypeFontProgram.Parse(data, "Diagnosed joining");
        var options = PdfTextShapingOptions.ForRendering("Diagnosed joining", PdfTextShapingMode.OpenTypeLigatures,
            shapingProvider: explicitManaged ? OfficeManagedTextShapingProvider.Instance : null);

        PdfGlyphRun run = font.ShapeText(text, options);

        Assert.True(font.TryGetGlyphId(0xFE91, out int initialBeh));
        Assert.True(font.TryGetGlyphId(0xFE96, out int finalTeh));
        Assert.True(font.TryGetGlyphId(0x064E, out int fatha));
        Assert.Equal(new[] { finalTeh, initialBeh, fatha }, run.Glyphs.Select(glyph => glyph.GlyphId));
        Assert.Equal(new[] { 2, 0, 1 }, run.Glyphs.Select(glyph => glyph.TextIndex));
        Assert.Equal(text, run.ActualText);
        Assert.Null(run.SourceShapingResult);
        Assert.False(run.IsAutomaticallyShaped);
    }

    [Fact]
    public void DiagnosedFallbackRetainsExistingUnsupportedLookupDecline() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature(0x05D0, 0x05B7,
            scriptTag: "hebr", lookupFlags: 8);
        var request = new OfficeTextShapingRequest("\u05D0\u05B7", "Unsupported lookup", data, false, 1000,
            OfficeTextDirection.RightToLeft, "he", featureSettings: OfficeTextFeatureSettings.Default.With("liga", 1));

        Assert.Null(OfficeManagedTextShapingProvider.Instance.ShapeDiagnosedFallback(request));
    }

    [Fact]
    public void DeclinedComplexScriptRetainsFallbackDiagnostic() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x20, 0x0915, 0x094D, 0x0937);
        var report = new PdfConversionReport();
        PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report).UseManagedTextShaping()
            .EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(p => p.AddText("\u0915\u094D\u0937")).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EmbeddedCompositeJustificationPositionsWordsAtMeasuredGap(bool cff) {
        byte[] data = File.ReadAllBytes((cff ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont() : PdfComplianceTestFonts.FindBundledTrueTypeFont())!);
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(250), global::OfficeIMO.OfficeLength.Points(792)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20) }
        } }
            .EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test");
        byte[] pdf = PdfDocument.Create(options).Paragraph(p => p.AddText("office affinity fine flow efficient office affinity fine flow efficient"), OfficeAlignment.Justify).ToBytes();
        using var reader = UglyToad.PdfPig.PdfDocument.Open(pdf);
        var firstLine = reader.GetPage(1).GetWords().GroupBy(word => System.Math.Round(word.BoundingBox.Bottom, 1))
            .OrderByDescending(group => group.Key).First().OrderBy(word => word.BoundingBox.Left).ToArray();
        Assert.True(firstLine.Length > 1);
        Assert.InRange(firstLine.Last().BoundingBox.Right, 225, 232);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DecliningConfiguredProviderRetainsAutomaticLatinLigatures(bool cff) {
        byte[] data = File.ReadAllBytes((cff ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont() : PdfComplianceTestFonts.FindBundledTrueTypeFont())!);
        var options = PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
            shapingProvider: OfficeManagedTextShapingProvider.Instance);
        var run = cff ? PdfOpenTypeCffFontProgram.Parse(data, "Test").ShapeText("office", options)
            : PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText("office", options);
        Assert.True(run.Glyphs.Count < 6);
        Assert.Equal("office", string.Concat(run.Glyphs.Select(g => g.UnicodeText)));
    }

    [Fact]
    public void AutomaticLatinHonorsExplicitRtlNeutralMirroring() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('(', ')', '[', ']');
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        var run = font.ShapeText("([)]", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
            direction: OfficeTextDirection.RightToLeft));
        // Reverse visual order with mirrored parentheses/brackets: [(])
        Assert.Equal(new[] { 3, 1, 4, 2 }, run.Glyphs.Select(g => g.GlyphId));
        Assert.Equal("([)]", run.ActualText);
    }

    [Fact]
    public void TwoByteLogicalGlyphCodesIgnorePdfWordSpacing() {
        var glyphs = new[] { new PdfGlyphInfo(32, " ", 0, 600, 600, 0, 0, 0), new PdfGlyphInfo(33, "A", 1, 600, 600, 0, 0, 0) };
        var output = new System.Text.StringBuilder();
        // Tw never advances two-byte codes, so the run ends at 40 + 2 * 6 and the
        // following same-line move needs neither a text matrix nor a TJ adjustment.
        new ContentStreamBuilder(output).BeginText().TextMatrix(40, 400).WordSpacing(20)
            .ShowText(new PdfGlyphRun(glyphs, System.Array.Empty<PdfTextEncodingDiagnostic>(), preserveGlyphUnicode: true)
                .ToTextShowCommand().WithPinner(new IdentityPinner()), 10)
            .TextMatrix(52, 400).EndText();
        Assert.Contains("<00200021> Tj", output.ToString());
        Assert.DoesNotContain("52 400 Tm", output.ToString());
        Assert.DoesNotContain("TJ", output.ToString());
    }

    private sealed class IdentityPinner : IPdfGlyphTextPinner {
        public PdfTextPlacement? TextPlacement => null;

        public double GetDesignWidth1000(int glyphId, int encodedWidth) => encodedWidth;

        public bool TryResolveCode(int glyphId, string unicodeText, out int code) {
            code = glyphId;
            return true;
        }
    }

    [Fact]
    public void RedactingOneOrdinaryCharacterPreservesOtherCharactersInWord() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 'A', 'a', 'h', 'l', 'p');
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }.EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Canvas(c => c.Text("Alpha", global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(30), fontSize: global::OfficeIMO.OfficeLength.Points(12))).ToBytes();
        using var reader = UglyToad.PdfPig.PdfDocument.Open(pdf);
        var target = reader.GetPage(1).Letters.Single(letter => letter.Value == "p").BoundingBox;
        byte[] redacted = PdfRedactionApplier.Apply(pdf, new[] { new PdfRedactionArea(1,
            target.Left + 0.1, target.Bottom - 0.1, target.Width - 0.2, target.Height + 0.2, "character") });
        Assert.Equal("Alha", string.Concat(PdfReadDocument.Open(redacted).Pages[0].GetTextSpans().Select(span => span.Text)));
        Assert.Equal("Al ha", PdfTextExtractor.ExtractAllText(redacted).Trim());
    }
    [Theory]
    [InlineData(0x0259)]
    [InlineData(0x1D00)]
    [InlineData(0x02E0)]
    [InlineData(0x2071)]
    [InlineData(0x2160)]
    [InlineData(0xFF21)]
    [InlineData(0x1DF25)]
    public void LatinRepertoireUsesRequiredFontFeatures(int first) {
        string text = char.ConvertFromUtf32(first) + "A";
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithRequiredLigature("ccmp", first, 'A');
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        var run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(3, Assert.Single(run.Glyphs).GlyphId);
        Assert.Equal(text, run.Glyphs[0].UnicodeText);
        byte[] unsupported = ManagedTextShapingTestAssets.CreateFontWithRequiredLigature("ccmp", first, 'A', 2);
        var report = new PdfConversionReport();
        PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, unsupported, "Test"))
            .Paragraph(p => p.AddText(text)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution");
    }

    [Theory]
    [InlineData("\u03B1\u00B5\u03B2", false)]
    [InlineData("\u00B5", false)]
    [InlineData("A\u00B5B", true)]
    public void CommonMicroSignDoesNotEstablishLatinScript(string text, bool substituted) {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithCommonSubstitution(false, true), "Test");
        var shaped = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(text, string.Concat(shaped.Glyphs.Select(g => g.UnicodeText)));
        Assert.Equal(text.Length + (substituted ? 1 : 0), shaped.Glyphs.Count);
    }

    [Theory]
    [InlineData("\u200E")]
    [InlineData("\u200F")]
    [InlineData("\u202A\u202C")]
    public void RetainedDirectionalControlsRemainLigatureBoundaries(string controls) {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn", blankSpace: true), "Test");
        string text = "f" + controls + "i";
        var shaped = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        PdfGlyphInfo[] visible = shaped.Glyphs.Where(glyph => glyph.AdvanceWidth1000 != 0).ToArray();
        Assert.Equal(new[] { 1, 2 }, visible.Select(g => g.GlyphId));
        Assert.Equal(new[] { 0, controls.Length + 1 }, visible.Select(g => g.TextIndex));
        PdfDefaultControlAdmissionTests.AssertCompleteControlSource(text, shaped);
    }

    [Theory]
    [InlineData("\u200E,A")]
    [InlineData("A,\u200E")]
    [InlineData("A\u200E,B")]
    public void RetainedControlsPreserveCommonScriptContextAtRunEdges(string text) {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithCommonSubstitution(false, blankSpace: true), "Test");
        var shaped = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(3 + (text.Contains("B") ? 1 : 0), shaped.Glyphs.Count(glyph => glyph.AdvanceWidth1000 != 0));
        int comma = text.IndexOf(',');
        Assert.Contains(shaped.Glyphs, glyph => glyph.GlyphId == 3 && glyph.UnicodeText == "," && glyph.TextIndex == comma);
        Assert.Contains(shaped.Glyphs, glyph => glyph.GlyphId == 4 && glyph.UnicodeText.Length == 0 && glyph.TextIndex == comma);
        PdfDefaultControlAdmissionTests.AssertCompleteControlSource(text, shaped);
    }
    [Theory]
    [InlineData("\u03B1,\u03B2", false)]
    [InlineData("\u0410,\u0411", false)]
    [InlineData(",\u03B1", false)]
    [InlineData("\u03B1,", false)]
    [InlineData("\u03B1,A", false)]
    [InlineData("A,\u03B1", false)]
    [InlineData(",", false)]
    [InlineData("A,B", true)]
    [InlineData(",A", true)]
    [InlineData("A,", true)]
    public void CommonCharactersInheritAdjacentStrongScript(string text, bool substituted) {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithCommonSubstitution(false), "Test");
        var scalar = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.UnicodeScalar));
        var shaped = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(text, string.Concat(shaped.Glyphs.Select(g => g.UnicodeText)));
        if (substituted) Assert.Equal(scalar.Glyphs.Count + 1, shaped.Glyphs.Count);
        else Assert.Equal(scalar.Glyphs.Select(g => g.GlyphId), shaped.Glyphs.Select(g => g.GlyphId));
    }

    [Theory]
    [InlineData("\u03B1,\u03B2", false)]
    [InlineData("\u0410,\u0411", false)]
    [InlineData(",", false)]
    [InlineData("A,B", true)]
    [InlineData("\u03B1,A", true)]
    public void UnsupportedLatinFeaturesWarnOnlyForEligibleInput(string text, bool warningExpected) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithCommonSubstitution(true);
        var report = new PdfConversionReport();
        PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(p => p.AddText(text)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal(warningExpected, report.Warnings.Any(w => w.Code == "unsupported-font-ligature-substitution"));
    }
    [Theory]
    [InlineData("A\u0301")]
    [InlineData("\u03B1\u0301")]
    [InlineData("\u0301")]
    public void UnpositionedMarkedFontRetainsDiagnosedNominalFallback(string text) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithInheritedMarkSubstitution();
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        var scalar = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.UnicodeScalar));
        int successes = 0;
        var shaped = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
            providerShapedTextRecorder: (_, _, _, _) => successes++));
        Assert.Equal(text, string.Concat(shaped.Glyphs.Select(g => g.UnicodeText)));
        Assert.Equal(scalar.Glyphs.Select(g => g.GlyphId), shaped.Glyphs.Select(g => g.GlyphId));
        Assert.Equal(text, shaped.ActualText);
        Assert.Equal(0, successes);
        var report = new PdfConversionReport();
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report)
                .EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(paragraph => paragraph.AddText(text)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal(text, PdfReadDocument.Open(pdf).ExtractText().Trim());
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-mark-positioning-or-joiner-shaping");
        Assert.True(report.HasLoss);
    }

    [Fact]
    public void InkedSoftHyphenCannotBecomeAnAcceptedBlankControl() {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithInheritedMarkSubstitution(), "Test");
        Assert.Throws<ArgumentException>(() => font.ShapeText("\u00AD\u0301",
            PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LigatureSetUsesFontPreferenceOrder(bool longestFirst) {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithOrderedLigatures(longestFirst), "Test");
        var shaped = font.ShapeText("fin", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(longestFirst ? new[] { 5 } : new[] { 4, 3 }, shaped.Glyphs.Select(g => g.GlyphId));
        Assert.Equal("fin", string.Concat(shaped.Glyphs.Select(g => g.UnicodeText)));
    }
    [Theory]
    [InlineData("\u0628\u062A")]
    [InlineData("\u05D0\u05D1")]
    public void AutomaticModeShapesRightToLeftTextLikeTheManagedProvider(string text) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x0628, 0x062A, 0xFE91, 0xFE96, 0x05D0, 0x05D1);
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        var automatic = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        var explicitManaged = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
            shapingProvider: OfficeManagedTextShapingProvider.Instance));
        Assert.Equal(explicitManaged.Glyphs.Select(glyph => glyph.GlyphId), automatic.Glyphs.Select(glyph => glyph.GlyphId));
        // Glyphs are in visual (right-to-left) order; their text reads back logically.
        Assert.Equal(text, string.Concat(automatic.Glyphs.Reverse().Select(glyph => glyph.UnicodeText)));
        Assert.Equal(explicitManaged.TotalAdvanceWidth1000, automatic.TotalAdvanceWidth1000);
    }
    [Fact]
    public void RedactingMixedWhitespaceLigaturePreservesFollowingWord() {
        byte[] data = ManagedTextShapingTestAssets.CreateMixedWhitespaceLigatureFont();
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }.EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Canvas(canvas => canvas.Text("A B", global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(40), global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(30), fontSize: global::OfficeIMO.OfficeLength.Points(12))).ToBytes();
        var spans = PdfReadDocument.Open(pdf).Pages[0].GetTextSpans();
        var first = spans.First(span => span.Text.Contains("A"));
        Assert.Contains("B", PdfTextExtractor.ExtractAllText(pdf));
        Assert.True(first.TryGetGlyphs(out var glyphs));
        PdfTextGlyph cluster = glyphs.First(glyph => glyph.Text.Contains("A"));
        byte[] redacted = PdfRedactionApplier.Apply(pdf, new[] { new PdfRedactionArea(1,
            cluster.X, first.Y - first.FontSize * 1.5, cluster.Advance - 0.1, first.FontSize * 2, "cluster") });
        string extracted = PdfTextExtractor.ExtractAllText(redacted);
        Assert.DoesNotContain("A", extracted);
        Assert.Contains("B", extracted);
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ContextScanningConsumesInputButNotLookahead(bool lookahead) {
        var request = new OfficeTextShapingRequest("AAA", "Test",
            ManagedTextShapingTestAssets.CreateFontWithContextInputOrLookahead(lookahead), false, 1000,
            direction: OfficeTextDirection.LeftToRight, language: "en", featureSettings: OfficeTextFeatureSettings.Default.With("calt", 1));
        var result = Assert.IsType<OfficeTextShapingResult>(OfficeManagedTextShapingProvider.Instance.ShapeText(request));
        Assert.Equal(lookahead ? new[] { 2, 2, 1 } : new[] { 2, 1, 1 }, result.Glyphs.Select(glyph => glyph.GlyphId));
        Assert.Equal("AAA", string.Concat(result.Glyphs.Select(glyph => glyph.UnicodeText)));
    }
    [Theory]
    [InlineData(0x05D0)]
    [InlineData(0x0627)]
    [InlineData(0x0915)]
    public void MixedComplexTextStillShapesLatinSegment(int neighbor) {
        string text = "fi " + char.ConvertFromUtf32(neighbor);
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateMixedLatinLigatureFont(neighbor), "Test");
        var run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        // A run mixing Latin with Arabic joining goes to the managed Arabic path (this font has no joining
        // forms, so it falls back to nominal glyphs); other scripts keep the default Latin ligature.
        if (neighbor == 0x0627) {
            Assert.Equal("fi", string.Concat(run.Glyphs.Take(2).Select(glyph => glyph.UnicodeText)));
            return;
        }
        Assert.Equal(3, run.Glyphs.Count);
        Assert.Contains(run.Glyphs, glyph => glyph.GlyphId == 5 && glyph.UnicodeText == "fi");
        Assert.Equal(text, run.ActualText);
        if (neighbor == 0x0915) Assert.False(run.IsAutomaticallyShaped);
    }
    [Fact]
    public void ExplicitKerningWorksWithoutGsubInDefaultMode() {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithKerning('A', 'V', -100), "Test");
        var scalar = font.ShapeText("AV", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.UnicodeScalar,
            featureSettings: OfficeTextFeatureSettings.Default.With("kern", 1)));
        var automatic = font.ShapeText("AV", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
            featureSettings: OfficeTextFeatureSettings.Default.With("kern", 1)));
        Assert.Equal(scalar.TotalAdvanceWidth1000, automatic.TotalAdvanceWidth1000);
        Assert.Contains(automatic.Glyphs, glyph => glyph.HasPositioning);
        Assert.Equal(font.ShapeText("AV", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.UnicodeScalar)).TotalAdvanceWidth1000 - 100,
            automatic.TotalAdvanceWidth1000);
    }

    [Theory]
    [InlineData(0x1AB0)]
    [InlineData(0x1DC0)]
    [InlineData(0x20D0)]
    [InlineData(0xFE20)]
    public void RequiredCompositionKeepsSupplementaryCombiningMarks(int mark) {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithRequiredLigature("ccmp", 'A', mark), "Test");
        string text = "A" + char.ConvertFromUtf32(mark);
        var run = font.ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(3, Assert.Single(run.Glyphs).GlyphId);
        Assert.Equal(text, run.Glyphs[0].UnicodeText);
    }

    [Theory]
    [InlineData("ccmp", 'A', 'B')]
    [InlineData("liga", 's', 't')]
    public void UnsupportedSelectedFeaturesWarnWithoutPresentationSequence(string tag, char first, char second) {
        byte[] data = tag == "ccmp" ? ManagedTextShapingTestAssets.CreateFontWithRequiredLigature(tag, first, second, 2)
            : ManagedTextShapingTestAssets.CreateFontWithLigature(first, second, scriptTag: "latn", subtableFormat: 2);
        var report = new PdfConversionReport();
        PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(p => p.AddText(new string(new[] { first, second }))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution");
    }

    [Fact]
    public void UnsupportedLookupOutsideTheRunsGlyphsReportsNoLoss() {
        // The declined ligature starts only on 's'; a run of 't' cannot reach it.
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature('s', 't', scriptTag: "latn", subtableFormat: 2);
        var report = new PdfConversionReport();
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(p => p.AddText("tt")).ToBytes();
        Assert.Contains("tt", PdfReadDocument.Open(pdf).ExtractText());
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution");
    }

    [Theory]
    [InlineData("A ")]
    [InlineData("A B")]
    [InlineData(" A")]
    public void MixedWhitespaceClusterDoesNotOwnFollowingWord(string source) {
        var glyphs = new[] { new PdfGlyphInfo(1, source, 0, 600, 600, 0, 0, 0), new PdfGlyphInfo(2, "B", source.Length, 600, 600, 0, 0, 0) };
        var output = new System.Text.StringBuilder();
        new ContentStreamBuilder(output).BeginText().TextMatrix(40, 400)
            .ShowText(new PdfGlyphRun(glyphs, System.Array.Empty<PdfTextEncodingDiagnostic>(), preserveGlyphUnicode: true).ToTextShowCommand(), 12).EndText();
        Assert.Equal(2, output.ToString().Split(new[] { "/ActualText" }, System.StringSplitOptions.None).Length - 1);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void LookupStopsAfterFirstMatchingSubtable(bool nested, bool extension) {
        var request = new OfficeTextShapingRequest("A", "Test",
            ManagedTextShapingTestAssets.CreateFontWithLookupScanningScenario(nested, extension, false), false, 1000,
            direction: OfficeTextDirection.LeftToRight, language: "en", featureSettings: OfficeTextFeatureSettings.Default.With("calt", 1));
        var result = Assert.IsType<OfficeTextShapingResult>(OfficeManagedTextShapingProvider.Instance.ShapeText(request));
        Assert.Equal(new[] { 3, 4 }, result.Glyphs.Select(g => g.GlyphId));
        Assert.Equal("A", string.Concat(result.Glyphs.Select(g => g.UnicodeText)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ContextualScanSkipsInsertedOutput(bool extension) {
        var request = new OfficeTextShapingRequest("A", "Test",
            ManagedTextShapingTestAssets.CreateFontWithLookupScanningScenario(true, extension, true), false, 1000,
            direction: OfficeTextDirection.LeftToRight, language: "en", featureSettings: OfficeTextFeatureSettings.Default.With("calt", 1));
        var result = Assert.IsType<OfficeTextShapingResult>(OfficeManagedTextShapingProvider.Instance.ShapeText(request));
        Assert.Equal(new[] { 3, 2 }, result.Glyphs.Select(g => g.GlyphId));
        Assert.Equal("A", string.Concat(result.Glyphs.Select(g => g.UnicodeText)));
    }
    [Theory]
    [InlineData("ccmp")]
    [InlineData("rlig")]
    public void MandatoryLanguageFeatureCannotBeDisabled(string tag) {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithRequiredLigature(tag), "Test");
        var run = font.ShapeText("fi", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
            featureSettings: OfficeTextFeatureSettings.Default.With(tag, 0)));
        Assert.Equal((ushort)3, Assert.Single(run.Glyphs).GlyphId);
        Assert.Equal("fi", run.Glyphs[0].UnicodeText);
    }

    [Fact]
    public void OversizedLookupListDeclinesShapingAndRetainsDiagnostic() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithOversizedLookupList();
        var report = new PdfConversionReport();
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report)
            .EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test")).Paragraph(p => p.AddText("fi")).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains("fi", PdfReadDocument.Open(pdf).ExtractText());
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ContextRecordsCountGlyphsThatEarlierRecordsInserted(bool expansionLast) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithContextualExpansion(expansionLast);
        var request = new OfficeTextShapingRequest("AB", "Test", data, false, 1000,
            direction: OfficeTextDirection.LeftToRight, language: "en",
            featureSettings: OfficeTextFeatureSettings.Default.With("calt", 1));
        var result = OfficeManagedTextShapingProvider.Instance.ShapeText(request);
        Assert.NotNull(result);
        // After A has become two glyphs, the record for the second place finds the inserted one, which it leaves alone.
        Assert.Equal(new[] { 3, 4, expansionLast ? 3 : 2 }, result!.Glyphs.Select(glyph => glyph.GlyphId));
        Assert.Equal(new[] { 0, 0, 1 }, result.Glyphs.Select(glyph => glyph.TextIndex));
        Assert.Equal(new[] { "A", "", "B" }, result.Glyphs.Select(glyph => glyph.UnicodeText));
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DefaultLigaturesUseFontGlyphsAndPreserveSourceText(bool cff) {
        string? path = cff ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont() : PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(path);
        byte[] data = File.ReadAllBytes(path!);
        var shaping = PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures);
        PdfGlyphRun run = cff ? PdfOpenTypeCffFontProgram.Parse(data, "Test").ShapeText("office", shaping)
            : PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText("office", shaping);
        Assert.True(run.Glyphs.Count < 6);
        Assert.Equal("office", string.Concat(run.Glyphs.Select(glyph => glyph.UnicodeText)));
        Assert.Null(run.ActualText);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test");
        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("office affinity fine flow")).ToBytes();
        Assert.Contains("office affinity fine flow", PdfReadDocument.Open(pdf).ExtractText());
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution");
        if (!cff) {
            var font = PdfTrueTypeFontProgram.Parse(data, "Test");
            Assert.Equal(run.TotalAdvanceWidth1000 * 12D / 1000, font.MeasureTextWidth("office", 12, PdfTextShapingMode.OpenTypeLigatures), 5);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExplicitLigatureDisableAndScalarModeKeepSeparateGlyphs(bool cff) {
        byte[] data = File.ReadAllBytes((cff ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont() : PdfComplianceTestFonts.FindBundledTrueTypeFont())!);
        var disabled = PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
            featureSettings: OfficeTextFeatureSettings.Default.With("liga", 0));
        var scalar = PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.UnicodeScalar);
        PdfGlyphRun Shape(PdfTextShapingOptions options) => cff ? PdfOpenTypeCffFontProgram.Parse(data, "Test").ShapeText("office", options)
            : PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText("office", options);
        Assert.Equal(6, Shape(disabled).Glyphs.Count);
        Assert.Equal(6, Shape(scalar).Glyphs.Count);
    }
    [Fact]
    public void DefaultLigaturesDoNotRequirePresentationCodePoints() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn");
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        var run = font.ShapeText("fi", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Single(run.Glyphs);
        Assert.Equal("fi", run.Glyphs[0].UnicodeText);
        Assert.Equal(2, font.ShapeText("fi", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.UnicodeScalar)).Glyphs.Count);
    }

    [Fact]
    public void OtherScriptLigaturesDoNotWarnForLatinText() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "arab");
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test");
        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("fi")).ToBytes();
        Assert.Contains("fi", PdfReadDocument.Open(pdf).ExtractText());
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RunPreflightKeepsRequiredLossAlongsideOptionalWarning(bool optionalFirst) {
        byte[] data = ManagedTextShapingTestAssets.CreateOptionalAndExplicitLookupFont();
        var optional = new PdfTextRun("fi");
        var explicitRun = new PdfTextRun("fi").WithFeatureSettings(OfficeTextFeatureSettings.Default.With("calt", 1));
        var runs = optionalFirst ? new[] { optional, explicitRun } : new[] { explicitRun, optional };
        var impacts = PdfTextDiagnostics.AnalyzeAdvancedTextLayoutRuns(runs, data)
            .Where(d => d.Code == "unsupported-font-ligature-substitution").Select(d => d.ToConversionWarning().LossKind).ToArray();
        Assert.Contains(OfficeConversionLossKind.Approximation, impacts);
        Assert.Contains(OfficeConversionLossKind.None, impacts);
    }

    [Fact]
    public void ExplicitlyDisabledLigaDoesNotSubstituteOrBlockStrictSaving() {
        byte[] data = ManagedTextShapingTestAssets.CreateMixedFiFlFont();
        var settings = OfficeTextFeatureSettings.Default.With("liga", 0);
        var font = PdfTrueTypeFontProgram.Parse(data, "Mixed");
        var mode = PdfTextShapingMode.LatinLigatures;
        var run = font.ShapeText("flfi", PdfTextShapingOptions.ForRendering("Mixed", mode, featureSettings: settings));
        Assert.Equal(new[] { 2, 4, 2, 3 }, run.Glyphs.Select(g => g.GlyphId));
        Assert.DoesNotContain(PdfTextDiagnostics.AnalyzeAdvancedTextLayout("flfi", font, featureSettings: settings),
            d => d.Code == "unsupported-font-ligature-substitution");
        var options = new PdfCreateOptions { TextShapingMode = mode, DefaultTextFeatureSettings = settings }
            .EmbedStandardFont(PdfStandardFont.Helvetica, data, "Mixed");
        byte[] bytes = PdfDocument.Create(options).Paragraph(p => p.AddText("flfi")).ToBytes(
            options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Equal("flfi", PdfReadDocument.Open(bytes).ExtractText().Trim());
    }

    [Fact]
    public void PresentationAndGsubLigaturesShareARunWithoutChangingOpenTypeMode() {
        byte[] data = ManagedTextShapingTestAssets.CreateMixedFiFlFont();
        var font = PdfTrueTypeFontProgram.Parse(data, "Mixed");
        var mode = PdfTextShapingMode.LatinLigatures;
        var run = font.ShapeText("flfi", PdfTextShapingOptions.ForRendering("Mixed", mode));
        Assert.Equal(new[] { 5, 6 }, run.Glyphs.Select(g => g.GlyphId));
        Assert.Equal(new[] { "fl", "fi" }, run.Glyphs.Select(g => g.UnicodeText));
        Assert.Equal((double)run.TotalAdvanceWidth1000, font.MeasureTextWidth("flfi", 1000, mode));
        var gsub = font.ShapeText("flfi", PdfTextShapingOptions.ForRendering("Mixed", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(new[] { 2, 4, 6 }, gsub.Glyphs.Select(g => g.GlyphId));
        var options = new PdfCreateOptions { TextShapingMode = mode }.EmbedStandardFont(PdfStandardFont.Helvetica, data, "Mixed");
        byte[] pdf = PdfDocument.Create(options).Paragraph(p => p.AddText("flfi")).ToBytes(
            options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Equal("flfi", PdfReadDocument.Open(pdf).ExtractText().Trim());
    }

    [Fact]
    public void MissingPresentationFormDoesNotDiscardAnAdjacentPresentationOnlyGlyph() {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateMixedLatinLigatureFont(0xFB02), "Mixed");
        var mode = PdfTextShapingMode.LatinLigatures;
        var run = font.ShapeText("fifl", PdfTextShapingOptions.ForRendering("Mixed", mode));
        Assert.Equal(new[] { "f", "i", "fl" }, run.Glyphs.Select(g => g.UnicodeText));
        Assert.Equal((double)run.TotalAdvanceWidth1000, font.MeasureTextWidth("fifl", 1000, mode));
    }

    [Fact]
    public void OverlappingPresentationSuffixStillCoversTheLastLetter() {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateMixedLatinLigatureFont(0xFB02), "Mixed");
        var mode = PdfTextShapingMode.LatinLigatures;
        var run = font.ShapeText("ffl", PdfTextShapingOptions.ForRendering("Mixed", mode));
        Assert.Equal(new[] { "f", "fl" }, run.Glyphs.Select(g => g.UnicodeText));
        Assert.Equal((double)run.TotalAdvanceWidth1000, font.MeasureTextWidth("ffl", 1000, mode));
        var options = new PdfCreateOptions { TextShapingMode = mode }.EmbedStandardFont(PdfStandardFont.Helvetica,
            ManagedTextShapingTestAssets.CreateMixedLatinLigatureFont(0xFB02), "Mixed");
        byte[] pdf = PdfDocument.Create(options).Paragraph(p => p.AddText("ffl")).ToBytes(
            options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Equal("ffl", PdfReadDocument.Open(pdf).ExtractText().Trim());
    }

    [Fact]
    public void PresentationOnlyNeighborCannotHideUnappliedRequiredComposition() {
        byte[] font = ManagedTextShapingTestAssets.CreateMixedLatinLigatureFont(0xFB02, required: true);
        var options = new PdfCreateOptions { TextShapingMode = PdfTextShapingMode.LatinLigatures }
            .EmbedStandardFont(PdfStandardFont.Helvetica, font, "Mixed");
        using var document = PdfDocument.Create(options).Paragraph(p => p.AddText("flfi"));
        var error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(
            options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Contains(error.Report.Diagnostics, d => d.Code == "unsupported-font-ligature-substitution" &&
            d.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void LatinModeHonorsRequiredCompositionWithoutLiga() {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateFontWithRequiredLigature("ccmp"), "Test");
        var run = font.ShapeText("fi", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.LatinLigatures));
        Assert.Equal(3, Assert.Single(run.Glyphs).GlyphId);
    }

    [Fact]
    public void OptionalWarningCannotMaskRequiredShapingLossInAnotherFont() {
        var fonts = new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Optional", ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn", subtableFormat: 2)),
            new PdfEmbeddedFontFallbackCandidate("Required", ManagedTextShapingTestAssets.CreateFontWithRequiredLigature("ccmp", 'a', 'b', 2))
        }, new[] { PdfStandardFont.Helvetica, PdfStandardFont.TimesRoman });
        var report = new PdfConversionReport();
        Assert.True(fonts.TryPlanTextRuns("fiab", out _, report: report));
        Assert.Contains(report.Warnings, w => w.Code == "unsupported-font-ligature-substitution" && w.LossKind == OfficeConversionLossKind.None);
        Assert.Contains(report.Warnings, w => w.Code == "unsupported-font-ligature-substitution" && w.LossKind == OfficeConversionLossKind.Approximation);
        Assert.True(report.HasLoss);
    }

    [Theory]
    [InlineData("latn", 4)]
    [InlineData("DFLT", 4)]
    [InlineData("arab", 1)]
    public void LatinModeUsesSelectedChainedExtensionLookupsWithoutPresentationGlyphs(string script, int expectedFirstGlyph) {
        byte[] data = ManagedTextShapingTestAssets.CreateChainedFiFont(script);
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        var mode = PdfTextShapingMode.LatinLigatures;
        var shaping = PdfTextShapingOptions.ForRendering("Test", mode);
        var run = font.ShapeText("fifi", shaping);
        Assert.Equal(expectedFirstGlyph == 4 ? new[] { 4, 4 } : new[] { 1, 2, 1, 2 }, run.Glyphs.Select(g => g.GlyphId));
        Assert.Equal((double)run.TotalAdvanceWidth1000, font.MeasureTextWidth("fifi", 1000, mode));
        Assert.Equal(1, Assert.Single(font.ShapeText("f", shaping).Glyphs).GlyphId);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { TextShapingMode = mode }.ReportDiagnosticsTo(report)
            .EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test");
        byte[] pdf = PdfDocument.Create(options).Paragraph(p => p.AddText("fifi")).ToBytes(
            options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Equal("fifi", PdfReadDocument.Open(pdf).ExtractText().Trim());
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution");
    }

    [Theory]
    [InlineData("liga")]
    [InlineData("ccmp")]
    [InlineData("rlig")]
    public void DeclinedRequiredFeaturesStillBlockStrictSave(string tag) {
        byte[] data = tag == "rlig"
            ? ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', tag, "latn", subtableFormat: 2)
            : ManagedTextShapingTestAssets.CreateFontWithRequiredLigature(tag, subtableFormat: 2);
        var options = new PdfCreateOptions().EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test");
        using var document = PdfDocument.Create(options).Paragraph(p => p.AddText("fi"));
        var error = Assert.Throws<OfficeConversionException>(() => document.ToBytes(
            options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Contains(error.Report.Diagnostics, d => d.Code == "unsupported-font-ligature-substitution" &&
            d.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void UnsupportedLookupPreservesScalarTextAndDiagnostic() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn", subtableFormat: 2);
        var run = PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText("fi",
            PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(2, run.Glyphs.Count);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test");
        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("fi")).ToBytes(options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail });
        Assert.Contains("fi", PdfReadDocument.Open(pdf).ExtractText());
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-font-ligature-substitution" &&
            warning.LossKind == OfficeConversionLossKind.None);
        report.ThrowIfLoss();
    }

    [Fact]
    public void AutomaticMarkedLatinRetainsCompleteSourceWithoutUnsupportedPositioningWarnings() {
        byte[] data = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledOpenTypeCffFont()!);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report).EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test");
        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("office e\u0301")).ToBytes();
        Assert.Equal("office e\u0301", PdfReadDocument.Open(pdf).ExtractText().Trim());
        Assert.DoesNotContain(report.Warnings, warning => warning.Code == "unsupported-font-mark-positioning"
            || warning.Code == "unsupported-mark-positioning-or-joiner-shaping");
        report.ThrowIfLoss();
    }

    [Fact]
    public void ImplicitComplexShapingRetainsLogicalActualTextInDefaultMode() {
        const string text = "\u202Efi\u202C";
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(true, 'f', 'i');
        var run = PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText(text,
            PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures,
                direction: OfficeTextDirection.RightToLeft));
        Assert.Equal(text, run.ActualText);
        PdfDefaultControlAdmissionTests.AssertCompleteControlSource(text, run);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void MixedPresentationAndSubstitutionGlyphsPreserveEachSource(bool cff, bool reverse) {
        byte[] data = File.ReadAllBytes((cff ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont() : PdfComplianceTestFonts.FindBundledTrueTypeFont())!);
        string first = reverse ? "fi" : "\uFB01";
        string second = reverse ? "\uFB01" : "fi";
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions().EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(paragraph => paragraph.AddText(first))
            .Paragraph(paragraph => paragraph.AddText(second)).ToBytes();
        string extracted = PdfReadDocument.Open(pdf).ExtractText();
        Assert.Contains("\uFB01", extracted);
        Assert.Contains("fi", extracted);
    }

    [Fact]
    public void SuccessfulProgramDoesNotSuppressAnotherProgramsFallbackWarning() {
        byte[] supported = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn");
        byte[] unsupported = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', scriptTag: "latn", subtableFormat: 2);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report)
            .EmbedStandardFont(PdfStandardFont.Helvetica, supported, "SharedName")
            .EmbedStandardFont(PdfStandardFont.HelveticaBold, unsupported, "SharedName");
        byte[] pdf = PdfDocument.Create(options).Paragraph(paragraph => { paragraph.AddText("fi"); paragraph.AddText("fi").Bold(); }).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Contains("unsupported-font-ligature-substitution", report.Warnings.Select(warning => warning.Code));
    }

    [Theory]
    [InlineData(0x03B1, 0x03B2)]
    [InlineData(0x0430, 0x0431)]
    public void DefaultLatinLookupsDoNotSubstituteOtherScripts(int first, int second) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature(first, second, scriptTag: "latn");
        var run = PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText(char.ConvertFromUtf32(first) + char.ConvertFromUtf32(second),
            PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(2, run.Glyphs.Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PresentationCharacterDoesNotDisableNeighboringLatinLigatures(bool cff) {
        byte[] data = File.ReadAllBytes((cff ? PdfComplianceTestFonts.FindBundledOpenTypeCffFont() : PdfComplianceTestFonts.FindBundledTrueTypeFont())!);
        var settings = PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures);
        var run = cff ? PdfOpenTypeCffFontProgram.Parse(data, "Test").ShapeText("\uFB01 office", settings)
            : PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText("\uFB01 office", settings);
        Assert.True(run.Glyphs.Count < 8);
        Assert.Equal("\uFB01 office", string.Concat(run.Glyphs.Select(glyph => glyph.UnicodeText)));
    }

    [Fact]
    public void ExplicitRtlAutomaticRunKeepsOriginalLogicalText() {
        const string text = "()[]";
        byte[] data = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!);
        var run = PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText(text,
            PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures, direction: OfficeTextDirection.RightToLeft));
        Assert.Equal(text, run.ActualText);
    }

    [Fact]
    public void EnabledUnsupportedDiscretionaryLigaturesHaveFallbackDiagnostic() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', featureTag: "dlig", scriptTag: "latn", subtableFormat: 2);
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        Assert.Contains(PdfTextDiagnostics.AnalyzeAdvancedTextLayout("fi", font, featureSettings: OfficeTextFeatureSettings.Default.With("dlig", 1)),
            diagnostic => diagnostic.Code == "unsupported-font-ligature-substitution");
        Assert.DoesNotContain(PdfTextDiagnostics.AnalyzeAdvancedTextLayout("fi", font), diagnostic => diagnostic.Code == "unsupported-font-ligature-substitution");
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(1, false)]
    [InlineData(1, true)]
    public void RunLayoutDiagnosticsHonorEachRunsOptionalFeatures(int enabled, bool configuredRunFirst) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i', featureTag: "dlig", scriptTag: "latn", subtableFormat: 2);
        var configured = new PdfTextRun("fi").WithFeatureSettings(OfficeTextFeatureSettings.Default.With("dlig", enabled));
        var ordinary = new PdfTextRun("fi");
        var runs = configuredRunFirst ? new[] { configured, ordinary } : new[] { ordinary, configured };

        var diagnostics = PdfTextDiagnostics.AnalyzeAdvancedTextLayoutRuns(runs, data, source: "Run preflight");
        var substitutions = diagnostics.Where(diagnostic => diagnostic.Code == "unsupported-font-ligature-substitution").ToList();
        if (enabled == 1) {
            Assert.Single(substitutions);
            Assert.Equal("Run preflight", substitutions[0].Source);
        } else {
            Assert.Empty(substitutions);
        }
    }

    [Fact]
    public void LogicalWordScopeIncludesMultipleSubstitutionContinuations() {
        var glyphs = new[] {
            new PdfGlyphInfo(1, "A", 0, 600, 600, 0, 0, 0),
            new PdfGlyphInfo(2, "", 0, 600, 600, 0, 0, 0),
            new PdfGlyphInfo(3, "", 0, 600, 600, 0, 0, 0)
        };
        var output = new System.Text.StringBuilder();
        new ContentStreamBuilder(output).BeginText().TextMatrix(40, 400)
            .ShowText(new PdfGlyphRun(glyphs, System.Array.Empty<PdfTextEncodingDiagnostic>(), preserveGlyphUnicode: true).ToTextShowCommand(), 12).EndText();
        string content = output.ToString();
        Assert.Contains("<000100020003> Tj", content);
        Assert.Equal(1, content.Split(new[] { "/ActualText" }, System.StringSplitOptions.None).Length - 1);
    }

    [Fact]
    public void OverlappingSourceClustersShareOneRedactionScope() {
        var glyphs = new[] {
            new PdfGlyphInfo(1, "AB", 0, 600, 600, 0, 0, 0, logicalClusterStart: 0),
            new PdfGlyphInfo(2, "C", 2, 600, 600, 0, 0, 0, logicalClusterStart: 1)
        };
        var output = new System.Text.StringBuilder();
        new ContentStreamBuilder(output).BeginText().TextMatrix(40, 400)
            .ShowText(new PdfGlyphRun(glyphs, System.Array.Empty<PdfTextEncodingDiagnostic>(), preserveGlyphUnicode: true).ToTextShowCommand(), 12).EndText();
        string content = output.ToString();
        Assert.Contains("<00010002> Tj", content);
        Assert.Equal(1, content.Split(new[] { "/ActualText" }, System.StringSplitOptions.None).Length - 1);
    }

    [Fact]
    public void DefaultMultipleSubstitutionFallsBackBeforeQuadraticGlyphExpansion() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithMultipleSubstitution('A',
            scriptTag: "latn", featureTag: "liga");
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        PdfTextShapingOptions options = PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures);
        Assert.Equal(2, font.ShapeText("A", options).Glyphs.Count);
        string text = new string('A', 20000);

        PdfGlyphRun run = font.ShapeText(text, options);

        Assert.Equal(text.Length, run.Glyphs.Count);
        Assert.Equal(text, string.Concat(run.Glyphs.Select(glyph => glyph.UnicodeText)));
    }

    [Theory]
    [InlineData("A", true)]
    [InlineData("AB", false)]
    [InlineData("A ", false)]
    public void ComposedSubstitutionsKeepLogicalSourceAndContinuationOwnership(string text, bool continuationOnly) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithComposedMultipleLigature(text.Length > 1 ? text[1] : 'B', continuationOnly);
        var run = PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(text, string.Concat(run.Glyphs.Select(glyph => glyph.UnicodeText)));
        Assert.Equal(6, run.Glyphs.Last().GlyphId);
        Assert.Equal(0, run.Glyphs.Last().LogicalClusterStart);
        Assert.Equal(text.Length > 1 ? 1 : 0, run.Glyphs.Last().TextIndex);
        var output = new System.Text.StringBuilder();
        new ContentStreamBuilder(output).BeginText().TextMatrix(40, 400).ShowText(run.ToTextShowCommand(), 12).EndText();
        Assert.Equal(1, output.ToString().Split(new[] { "/ActualText" }, System.StringSplitOptions.None).Length - 1);
    }

    [Theory]
    [InlineData("A", true)]
    [InlineData("AB", false)]
    public void RedactionRemovesComposedContinuationPaint(string text, bool continuationOnly) {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithComposedMultipleLigature('B', continuationOnly);
        var run = PdfTrueTypeFontProgram.Parse(data, "Test").ShapeText(text, PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }.EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(paragraph => paragraph.AddText(text)).ToBytes();
        var span = PdfReadDocument.Open(pdf).Pages[0].GetTextSpans().First();
        string painted = "<" + string.Concat(run.Glyphs.Select(glyph => glyph.GlyphId.ToString("X4"))) + "> Tj";
        Assert.Contains(painted, PdfEncoding.Latin1GetString(pdf));
        byte[] redacted = PdfRedactionApplier.Apply(pdf, new[] { new PdfRedactionArea(1, span.X - 1, span.Y - span.FontSize * 1.5, span.FontSize, span.FontSize * 2, "cluster") });
        Assert.DoesNotContain(painted, PdfEncoding.Latin1GetString(redacted));
    }

    [Fact]
    public void RedactionRemovesEveryGlyphInDefaultMultipleSubstitutionCluster() {
        byte[] data = ManagedTextShapingTestAssets.CreateFontWithMultipleSubstitution('A', scriptTag: "latn", featureTag: "liga");
        var font = PdfTrueTypeFontProgram.Parse(data, "Test");
        var run = font.ShapeText("A", PdfTextShapingOptions.ForRendering("Test", PdfTextShapingMode.OpenTypeLigatures));
        Assert.Equal(2, run.Glyphs.Count);
        Assert.Equal("", run.Glyphs[1].UnicodeText);
        byte[] source = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }.EmbedStandardFont(PdfStandardFont.Helvetica, data, "Test"))
            .Paragraph(paragraph => paragraph.AddText("A")).ToBytes();
        var span = Assert.Single(PdfReadDocument.Open(source).Pages[0].GetTextSpans(), item => item.Text == "A");
        Assert.Equal(run.TotalAdvanceWidth1000 * span.FontSize / 1000D, span.Advance, 3);
        byte[] redacted = PdfRedactionApplier.Apply(source, new[] { new PdfRedactionArea(1, span.X - 1, span.Y - span.FontSize * 1.5, span.Advance + 2, span.FontSize * 2, "cluster") });
        Assert.DoesNotContain("A", PdfTextExtractor.ExtractAllText(redacted));
        Assert.DoesNotContain("<00030004> Tj", PdfEncoding.Latin1GetString(redacted));
    }

}
