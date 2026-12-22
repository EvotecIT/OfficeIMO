using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfVariationSequenceFallbackTests {
    // The document does not replace characters, so it fails when no font covers the sequence.
    [Theory]
    [InlineData("\u26D4", "\uFE0E")]
    [InlineData("\u26D4", "\uFE0F")]
    [InlineData("\U0001F600", "\uFE0E")]
    [InlineData("\U0001F600", "\uFE0F")]
    [InlineData("\u6F22", "\uFE0E")]
    [InlineData("\u6F22", "\uFE0F")]
    [InlineData("\u6F22", "\U000E0100")]
    public void CharacterIsWrittenWhenItsFontDoesNotListTheVariationSelector(string character, string selector) {
        var fallbacks = new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Symbols", ManagedTextShapingTestAssets.CreateFont(char.ConvertToUtf32(character, 0)))
        });
        string text = "A" + character + selector + "B \U0001D44E";
        using PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = false }.RegisterEmbeddedFontFallbacks(fallbacks));
        document.Paragraph(paragraph => paragraph.AddText(text));

        Assert.Empty(document.AnalyzeTextEncoding());
        Assert.Equal("A" + character + selector + "B a", PdfReadDocument.Open(document.ToBytes()).ExtractText().Trim());
    }

    [Theory]
    [InlineData("\u00A9\uFE0E\u6F22", 2)]
    [InlineData("\U0001D44E\U0001D44F\u00A9\uFE0E x\u6F22", 8)]
    public void UncoveredCharacterIsReportedAtItsPositionInTheRun(string text, int index) {
        PdfTextEncodingDiagnostic diagnostic = Assert.Single(PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
            new[] { new PdfTextRun(text) }, new PdfCreateOptions { EmbedDefaultFonts = false }, PdfStandardFont.Helvetica));

        Assert.Equal("U+6F22", diagnostic.CodePoint);
        Assert.Equal(index, diagnostic.Index);
    }

    [Fact]
    public void UncoveredMathematicalLettersAreReportedAtTheirPositions() {
        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
            new[] { new PdfTextRun("x\U0001D6C2\U0001D6C3") }, new PdfCreateOptions { EmbedDefaultFonts = false }, PdfStandardFont.Helvetica);

        Assert.Equal(new[] { ("U+03B1", 1), ("U+03B2", 3) }, diagnostics.Select(item => (item.CodePoint, item.Index)));
    }

    [Fact]
    public void ShapingWarningAfterASequenceNamesItsPositionInTheRun() {
        var fallbacks = new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Symbols", ManagedTextShapingTestAssets.CreateFont(0x26D4, 'x', 0x0301))
        });
        var report = new PdfConversionReport();
        PdfCreateOptions options = new PdfCreateOptions { EmbedDefaultFonts = false, TextShapingMode = PdfTextShapingMode.UnicodeScalar }
            .RegisterEmbeddedFontFallbacks(fallbacks).ReportDiagnosticsTo(report);
        using PdfDocument document = PdfDocument.Create(options);
        document.Paragraph(paragraph => paragraph.AddText("\u26D4\uFE0Ex\u0301"));

        document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        PdfConversionWarning warning = Assert.Single(report.Warnings, item => item.Source == "PdfParagraph" && item.Code == "unsupported-mark-positioning-or-joiner-shaping");
        Assert.Equal("3", warning.Details["index"]);
        Assert.Contains("index 3", warning.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("\u26D4\uFE0E", 0)]
    [InlineData("\u2764\uFE0F", 1)]
    public void InstalledFontsAreChosenForTheCharacterAndForItsEmojiSequence(string text, int emojiFonts) {
        var available = new[] {
            new PdfEmbeddedFontFallbackCandidate("Symbols", ManagedTextShapingTestAssets.CreateFont(0x26D4, 0x2764)),
            new PdfEmbeddedFontFallbackCandidate("Emoji", ManagedTextShapingTestAssets.CreateFont(0x2764, 0xFE0F))
        };
        var chosen = new List<PdfEmbeddedFontFallbackCandidate>();
        string required = PdfCharacterFallback.AddCharactersBehindSelectors(text);

        PdfCreateOptions.AddCoverageDrivenCandidates(available, required, 6, chosen, 0, required.Count(character => character >= ' '));

        Assert.Equal(1 + emojiFonts, chosen.Count);
    }
}
